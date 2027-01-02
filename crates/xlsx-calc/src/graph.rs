//! dependency graph: which formula cells read which cells, answering "when this
//! cell changes, which formulas must re-evaluate?".

mod builder;
mod snapshot;
mod snapshot_growth;

#[doc(hidden)]
pub use builder::DepGraphBuilder;
#[doc(hidden)]
pub use snapshot::SnapshotGraphBuilder;

use hashbrown::{HashMap, HashSet};
use std::collections::{BTreeMap, BTreeSet};
use std::sync::{Arc, OnceLock};

use xlsx_model::{
    CellRange, CellRef, CellValue, ColId, DefinedName, RowId, SheetId, Table, Workbook,
};

use crate::TableSpec;
use crate::deps::{offset_target, place_inputs, positional_argument, range_join_span, references};
use crate::eval::{ParseCache, parse_cached, parse_definition_cached};
use crate::functions::Func;
use crate::parser::Expr;
use crate::reference::table_rect;

/// bytes a case-folded lookup copies onto the stack before it allocates.
const FOLDED_STACK: usize = 64;

/// runs `f` with `name` lowercased the same way the graph's maps are keyed,
/// without allocating when the name is short and ASCII. names are folded into
/// a stack buffer; anything else (long, or non-ASCII where `to_lowercase` can
/// change the byte length) allocates.
fn with_folded<R>(name: &str, f: impl FnOnce(&str) -> R) -> R {
    let bytes = name.as_bytes();
    if name.is_ascii() && bytes.len() <= FOLDED_STACK {
        let mut buf = [0u8; FOLDED_STACK];
        for (slot, byte) in buf.iter_mut().zip(bytes) {
            *slot = byte.to_ascii_lowercase();
        }
        if let Ok(key) = std::str::from_utf8(&buf[..bytes.len()]) {
            return f(key);
        }
    }
    f(&name.to_lowercase())
}

/// a formula cell, normalized so `$`-anchoring never splits a node.
#[derive(Debug, Clone, Copy, PartialEq, Eq, Hash, PartialOrd, Ord)]
struct NodeKey {
    sheet: SheetId,
    row: RowId,
    col: ColId,
}

impl NodeKey {
    fn new(sheet: SheetId, cell: CellRef) -> Self {
        Self {
            sheet,
            row: cell.row,
            col: cell.col,
        }
    }

    fn cell(&self) -> CellRef {
        CellRef::new(self.row, self.col)
    }
}

/// case-insensitive names of functions whose value can change with no input
/// edit; cells calling them re-evaluate on every recalc. OFFSET joins them per
/// call site, but only where its target is not statically resolvable; INDIRECT
/// always does, since its target is a string the graph cannot read.
const VOLATILE_FNS: [&str; 6] = [
    "TODAY",
    "NOW",
    "RAND",
    "RANDBETWEEN",
    "RANDARRAY",
    "INDIRECT",
];

pub struct DepGraph {
    pub(crate) currency_coercion: std::sync::Mutex<Option<crate::coercion::CurrencyCoercion>>,
    /// sheet name -> id, snapshot at build time.
    names: HashMap<String, SheetId>,
    defined_names: Vec<DefinedName>,
    defined_name_indices: HashMap<(Option<SheetId>, String), usize>,
    /// table definitions keyed by lowercased name, snapshot at build time.
    tables: HashMap<String, Table>,
    /// forward edges: formula node -> the cells/ranges it reads (sheets resolved).
    deps: HashMap<NodeKey, NodeEntry>,
    /// reverse index by sheet: `(range, dependent)` pairs read into that sheet.
    by_sheet: HashMap<SheetId, SheetEdges>,
    /// formula cells that must re-evaluate every recalc regardless of edits.
    volatile: HashSet<NodeKey>,
    /// array anchors whose result fills more than their own cell: a formula
    /// reading anywhere in that rectangle depends on the anchor.
    spills: HashMap<NodeKey, CellRange>,
    /// the same rectangles grouped by sheet, indexed on first read.
    spills_by_sheet: HashMap<SheetId, SheetSpills>,
    /// parsed formula text -> ast, shared with recalc eval so each formula
    /// parses once across graph construction and every subsequent recalc.
    asts: ParseCache,
    /// formula cells the recalcs over this graph left unevaluated, with the
    /// uncomputable functions behind each, sorted; a recalc replaces the entry
    /// of every cell it evaluates.
    unevaluated: std::sync::Mutex<BTreeMap<NodeKey, Gap>>,
    /// the listed cells with no value of excel's to keep, with what a recalc
    /// wrote for them, so the next one writes them again. a cell holding
    /// anything else came from elsewhere, an undo or an op writing its value,
    /// and keeps it, unless it reads an answer: that computes like any
    /// formula. an entry outlives a value typed over the formula, so undoing
    /// that brings the answer back.
    answered: std::sync::Mutex<HashMap<NodeKey, Answer>>,
}

/// a read takes each rectangle at the first column they share. wide rectangles
/// are filed only at their start and checked separately for reads starting later.
#[derive(Debug, Default)]
struct SpillIndex {
    covering: BTreeMap<ColId, Vec<SpillEntry>>,
    opening: BTreeMap<ColId, Vec<SpillEntry>>,
    wide: Vec<(CellRange, SpillEntry)>,
}

#[derive(Debug, Clone, Copy)]
pub(crate) struct SpillEntry {
    pub(crate) anchor: (SheetId, RowId, ColId),
    first: RowId,
    last: RowId,
    /// the largest `last` of the entries of the column up to this one.
    through: RowId,
}

/// what a read touches: one rectangle, or a run of a column's entries.
pub(crate) enum SpillRead<'a> {
    One(&'a SpillEntry),
    Run(ColId, &'a [SpillEntry], std::ops::Range<usize>),
}

#[cfg(test)]
thread_local! {
    pub(crate) static SPILL_CHECKS: std::cell::Cell<usize> = const { std::cell::Cell::new(0) };
    pub(crate) static READER_CHECKS: std::cell::RefCell<ReaderChecks> = Default::default();
}

#[cfg(test)]
#[derive(Default)]
pub(crate) struct ReaderChecks {
    pub(crate) probes: usize,
    pub(crate) names: usize,
    pub(crate) indexed: HashSet<SheetId>,
}

impl SpillEntry {
    pub(crate) fn first(&self) -> RowId {
        #[cfg(test)]
        SPILL_CHECKS.set(SPILL_CHECKS.get() + 1);
        self.first
    }
}

impl SpillIndex {
    fn build(rectangles: &[(NodeKey, CellRange)]) -> Self {
        let mut index = Self::default();
        for &(at, range) in rectangles {
            let spill = SpillEntry {
                anchor: (at.sheet, at.row, at.col),
                first: range.start.row,
                last: range.end.row,
                through: range.end.row,
            };
            let start = range.start.col;
            index.opening.entry(start).or_default().push(spill);
            let last = if range.end.col - start >= 64 {
                index.wide.push((range, spill));
                start
            } else {
                range.end.col
            };
            for col in start..=last {
                index.covering.entry(col).or_default().push(spill);
            }
        }
        index.wide.sort_unstable_by_key(|(rect, _)| rect.start.col);
        let covering = index.covering.values_mut();
        for column in covering.chain(index.opening.values_mut()) {
            column.sort_unstable_by_key(|s| (s.first, s.anchor));
            let mut through = 0;
            for spill in column {
                through = through.max(spill.last);
                spill.through = through;
            }
        }
        index
    }

    fn reads(&self, range: CellRange) -> impl Iterator<Item = SpillRead<'_>> {
        use std::ops::Bound::{Excluded, Included};

        let first = self.covering.get_key_value(&range.start.col);
        let later = (Excluded(range.start.col), Included(range.end.col));
        let columns = first.into_iter().chain(self.opening.range(later));
        let runs = columns.flat_map(move |(&col, entries)| {
            let first = entries.partition_point(|s| s.first() < range.start.row);
            let last = entries.partition_point(|s| s.first() <= range.end.row);
            let run = match &entries[first..last] {
                [] => None,
                [one] => Some(SpillRead::One(one)),
                _ => Some(SpillRead::Run(col, entries, first..last)),
            };
            let earlier = entries[..first]
                .iter()
                .rev()
                .take_while(move |s| {
                    #[cfg(test)]
                    SPILL_CHECKS.set(SPILL_CHECKS.get() + 1);
                    s.through >= range.start.row
                })
                .filter(move |s| s.last >= range.start.row)
                .map(SpillRead::One);
            run.into_iter().chain(earlier)
        });
        let wide = self.wide.partition_point(|(rect, _)| {
            #[cfg(test)]
            SPILL_CHECKS.set(SPILL_CHECKS.get() + 1);
            rect.start.col < range.start.col
        });
        runs.chain(self.wide[..wide].iter().filter_map(move |(rect, spill)| {
            #[cfg(test)]
            SPILL_CHECKS.set(SPILL_CHECKS.get() + 1);
            rect.overlaps(&range).then_some(SpillRead::One(spill))
        }))
    }
}

/// what a recalc wrote for a formula with no value of excel's to keep.
#[derive(Debug, Clone, PartialEq)]
pub(crate) struct Answer {
    pub(crate) formula: String,
    pub(crate) value: CellValue,
}

#[derive(Clone, Debug)]
pub(crate) struct Gap {
    pub(crate) functions: Vec<String>,
    pub(crate) iterative: bool,
}

/// a formula cell whose result an engine gap reached, or that reads a cell an
/// uncomputable or unknown function left so. an uncomputable function's cell
/// is never written, keeping excel's cached value or a blank. an unknown
/// function's keeps excel's cached value too, but with none the engine's
/// answer stands: `#NAME?`, or what a handler made of it. iterative cycle
/// members keep their values. other gaps keep the cached value or
/// show the computed error when the file stored none.
#[derive(Debug, Clone, PartialEq, Eq)]
pub struct UnevaluatedCell {
    pub sheet: SheetId,
    pub cell: CellRef,
    /// the uncomputable and unknown functions involved, sorted; empty when
    /// no uncomputable or unknown function was involved.
    pub functions: Vec<String>,
}

/// rows per band of a [`ReaderIndex`]. a range is filed under the band its
/// first row falls in when it spans at most `MAX_RANGE_BANDS` bands, and in
/// one list per sheet otherwise.
const BAND_ROWS: u32 = 16;
const MAX_RANGE_BANDS: u32 = 16;
/// columns per block of a [`ReaderIndex`]'s tall ranges. a tall range is
/// filed under each of its columns when it spans at most `BLOCK_COLUMNS`,
/// under each block its columns touch when it touches at most
/// `MAX_TALL_BLOCKS`, and in one list per sheet otherwise.
const BLOCK_COLUMNS: u32 = 16;
const MAX_TALL_BLOCKS: u32 = 64;

type SheetEdges = IndexedEdges<(CellRange, NodeKey), ReaderLookup>;
type SheetSpills = IndexedEdges<(NodeKey, CellRange), SpillIndex>;

#[derive(Debug)]
struct IndexedEdges<E, I> {
    edges: Vec<E>,
    index: OnceLock<Box<I>>,
}

impl<E, I> Default for IndexedEdges<E, I> {
    fn default() -> Self {
        Self {
            edges: Vec::new(),
            index: OnceLock::new(),
        }
    }
}

impl<E, I> IndexedEdges<E, I> {
    fn edges_mut(&mut self) -> &mut Vec<E> {
        self.index.take();
        &mut self.edges
    }

    fn lookup(&self, build: fn(&[E]) -> I) -> &I {
        self.index.get_or_init(|| Box::new(build(&self.edges)))
    }
}

impl<E: PartialEq, I> PartialEq for IndexedEdges<E, I> {
    fn eq(&self, other: &Self) -> bool {
        self.edges == other.edges
    }
}

pub(crate) struct ReaderIndex<'g> {
    graph: &'g DepGraph,
    sheet: SheetId,
    lookup: Option<&'g ReaderLookup>,
    remaining: Option<Box<Remaining>>,
}

#[derive(Default)]
struct Remaining {
    lists: HashMap<(u32, u32), Vec<usize>>,
    wide: Option<Vec<usize>>,
    named: HashSet<usize>,
}

/// the reverse edges into one sheet by cell: single-cell reads by address,
/// short ranges by the band they start in, tall ones in a list, indexed by
/// the columns or column blocks of all but the widest.
#[derive(Debug, Default)]
struct ReaderLookup {
    edge_count: usize,
    cells: HashMap<(RowId, ColId), Vec<NodeKey>>,
    bands: HashMap<u32, Vec<(CellRange, NodeKey)>>,
    tall: Vec<(CellRange, NodeKey)>,
    tall_columns: HashMap<ColId, Vec<usize>>,
    tall_blocks: HashMap<u32, Vec<usize>>,
    wide: Vec<usize>,
}

impl ReaderIndex<'_> {
    /// the readers [`DepGraph::dependents_of`] yields for a cell of the
    /// indexed sheet.
    pub(crate) fn dependents_of(&self, cell: CellRef, out: &mut Vec<(SheetId, CellRef)>) {
        let at = NodeKey::new(self.sheet, cell);
        if self.graph.spills.contains_key(&at) {
            out.extend(self.graph.dependents_of(self.sheet, cell));
            return;
        }
        if let Some(lookup) = self.lookup {
            lookup.dependents_of(cell, out);
        }
    }

    /// readers in any order. `once` skips tall edges already returned by
    /// the index. fallback scans always return every matching edge.
    pub(crate) fn dependents_in_any_order(
        &mut self,
        cell: CellRef,
        once: bool,
        out: &mut Vec<(SheetId, CellRef)>,
    ) {
        let Some(lookup) = self.lookup else {
            return;
        };
        let at = NodeKey::new(self.sheet, cell);
        let remaining = (once && !lookup.tall.is_empty())
            .then(|| self.remaining.get_or_insert_default().as_mut());
        let Some(&spill) = self.graph.spills.get(&at) else {
            if remaining.is_some() {
                lookup.spill_readers(at, CellRange::new(cell, cell), remaining, out);
            } else {
                lookup.dependents_of(cell, out);
            }
            return;
        };
        let rows = u64::from(spill.end.row - spill.start.row) + 1;
        let cols = u64::from(spill.end.col - spill.start.col) + 1;
        if rows * cols > lookup.edge_count as u64 || !spill.contains(cell) {
            out.extend(self.graph.dependents_of(self.sheet, cell));
        } else {
            lookup.spill_readers(at, spill, remaining, out);
        }
    }
}

impl ReaderLookup {
    // with two callers, size-optimised builds otherwise slow down the loop.
    #[inline(always)]
    fn dependents_of(&self, cell: CellRef, out: &mut Vec<(SheetId, CellRef)>) {
        let target = CellRef::new(cell.row, cell.col);
        let band = cell.row / BAND_ROWS;
        let first = band.saturating_sub(MAX_RANGE_BANDS - 1);
        let readers = self.cells.get(&(cell.row, cell.col)).into_iter().flatten();
        let banded = (first..=band)
            .filter_map(|band| self.bands.get(&band))
            .flatten();
        // Each of the three lists is already ascending, and the caller dedupes
        // the walk through `expanded`, so chaining them yields the same readers
        // without collecting and sorting a Vec on every lookup.
        let tall = [
            self.tall_columns.get(&cell.col),
            self.tall_blocks.get(&(cell.col / BLOCK_COLUMNS)),
            Some(&self.wide),
        ]
        .into_iter()
        .flatten()
        .flatten()
        .map(|&at| &self.tall[at]);
        let ranged = banded
            .chain(tall)
            .filter(|(range, _)| range.contains(target));
        let nodes = readers.copied().chain(ranged.map(|&(_, node)| node));
        out.extend(nodes.map(|node| (node.sheet, node.cell())));
    }

    fn spill_readers(
        &self,
        anchor: NodeKey,
        spill: CellRange,
        remaining: Option<&mut Remaining>,
        out: &mut Vec<(SheetId, CellRef)>,
    ) {
        let (start, end) = (spill.start, spill.end);
        let matches = |range: CellRange, node: NodeKey| {
            #[cfg(test)]
            READER_CHECKS.with_borrow_mut(|checks| checks.probes += 1);
            range.overlaps(&spill) && (node != anchor || range.contains(anchor.cell()))
        };
        let mut visit = |range, node: NodeKey| {
            if matches(range, node) {
                out.push((node.sheet, node.cell()));
            }
        };
        for row in start.row..=end.row {
            for col in start.col..=end.col {
                #[cfg(test)]
                READER_CHECKS.with_borrow_mut(|checks| checks.probes += 1);
                let cell = CellRef::new(row, col);
                for &node in self.cells.get(&(row, col)).into_iter().flatten() {
                    visit(CellRange::new(cell, cell), node);
                }
            }
        }
        let first = (start.row / BAND_ROWS).saturating_sub(MAX_RANGE_BANDS - 1);
        for band in first..=end.row / BAND_ROWS {
            for &(range, node) in self.bands.get(&band).into_iter().flatten() {
                visit(range, node);
            }
        }
        let lists = [(&self.tall_columns, 1), (&self.tall_blocks, BLOCK_COLUMNS)];
        if let Some(rest) = remaining {
            let mut drain = |list: &mut Vec<usize>, wide: bool| {
                list.retain(|&id| {
                    let (range, node) = self.tall[id];
                    if !matches(range, node) {
                        return true;
                    }
                    // a multi-column edge can be filed under several columns or blocks.
                    if wide || range.start.col == range.end.col || rest.named.insert(id) {
                        out.push((node.sheet, node.cell()));
                    }
                    false
                });
            };
            for (index, width) in lists {
                for col in start.col / width..=end.col / width {
                    let Some(ids) = index.get(&col) else {
                        continue;
                    };
                    #[cfg(test)]
                    READER_CHECKS.with_borrow_mut(|checks| {
                        checks.indexed.insert(anchor.sheet);
                    });
                    let list = rest
                        .lists
                        .entry((width, col))
                        .or_insert_with(|| ids.clone());
                    drain(list, false);
                }
            }
            drain(rest.wide.get_or_insert_with(|| self.wide.clone()), true);
            return;
        }
        for (index, width) in lists {
            let first = start.col / width;
            for col in first..=end.col / width {
                for &id in index.get(&col).into_iter().flatten() {
                    let (range, node) = self.tall[id];
                    if col == first || col == range.start.col / width {
                        visit(range, node);
                    }
                }
            }
        }
        for &id in &self.wide {
            let (range, node) = self.tall[id];
            visit(range, node);
        }
    }
}

/// one formula node: its parsed ast and the cells/ranges it reads.
struct NodeEntry {
    ast: Arc<Expr>,
    edges: Vec<(SheetId, CellRange)>,
}

/// what evaluating a formula resolves by sheet name.
#[derive(Default)]
struct SheetResolution {
    /// in walk order: the sheet each qualifier names, positional ones and
    /// those of defined names too, and the definition each defined name binds
    /// to, through their bodies.
    bindings: Vec<SheetBinding>,
    /// whether it shows a cell's formula text, which names sheets.
    shows_formula_text: bool,
}

#[derive(PartialEq, Eq)]
enum SheetBinding {
    Sheet(Option<SheetId>),
    Name(Option<(SheetId, usize)>),
}

/// a defined name's formula without the `=` some producers store.
fn definition_source(defined: &DefinedName) -> &str {
    formula_source(&defined.formula)
}

/// stored formula text without the `=` some producers keep, which Excel
/// leaves out of the file; the stored text itself stays as it was read.
pub(crate) fn formula_source(formula: &str) -> &str {
    formula.strip_prefix('=').unwrap_or(formula)
}

impl DepGraph {
    /// record that the values this graph will recalculate were computed with
    /// `wb`'s currency evidence, for a graph built over an already edited copy.
    #[doc(hidden)]
    pub fn computed_with_currency_of(&self, wb: &Workbook) {
        *self
            .currency_coercion
            .lock()
            .unwrap_or_else(|err| err.into_inner()) =
            Some(crate::coercion::CurrencyCoercion::from_workbook(wb));
    }

    /// build the whole graph from a workbook's stored formulas; unparseable
    /// formulas are skipped.
    pub fn build(wb: &Workbook) -> Self {
        Self::build_with(wb, ParseCache::default())
    }

    /// [`Self::build`], moving in the asts `previous` holds for `wb`'s formulas.
    pub(crate) fn build_reusing(wb: &Workbook, previous: &DepGraph) -> Self {
        let mut pool = std::mem::take(&mut *previous.asts.lock().expect("parse cache poisoned"));
        if pool.is_empty() {
            return Self::build(wb);
        }
        let mut asts = HashMap::new();
        let cells = wb.sheets.iter().flat_map(|sheet| sheet.iter_cells());
        for formula in cells.filter_map(|(_, cell)| cell.formula.as_deref()) {
            if let Some((source, ast)) = pool.remove_entry(formula_source(formula)) {
                asts.insert(source, ast);
            }
        }
        Self::build_with(wb, std::sync::Mutex::new(asts))
    }

    fn build_with(wb: &Workbook, asts: ParseCache) -> Self {
        let names = wb
            .sheets
            .iter()
            .enumerate()
            .map(|(i, s)| (s.name.to_lowercase(), SheetId(i as u32)))
            .collect();
        let defined_names = wb.defined_names.clone();
        let mut defined_name_indices = HashMap::with_capacity(defined_names.len());
        for (index, defined) in defined_names.iter().enumerate() {
            defined_name_indices
                .entry((defined.local_sheet, defined.name.to_ascii_lowercase()))
                .or_insert(index);
        }
        let tables = wb
            .tables
            .iter()
            .map(|table| (table.name.to_lowercase(), table.clone()))
            .collect();
        let mut g = DepGraph {
            // the values a graph is built over were computed with this
            // evidence, so only a later change recomputes every formula
            currency_coercion: std::sync::Mutex::new(Some(
                crate::coercion::CurrencyCoercion::from_workbook(wb),
            )),
            names,
            defined_names,
            defined_name_indices,
            tables,
            deps: HashMap::new(),
            by_sheet: HashMap::new(),
            volatile: HashSet::new(),
            spills: HashMap::new(),
            spills_by_sheet: HashMap::new(),
            asts,
            unevaluated: std::sync::Mutex::default(),
            answered: std::sync::Mutex::default(),
        };
        for (i, sheet) in wb.sheets.iter().enumerate() {
            let sid = SheetId(i as u32);
            for (cell, c) in sheet.iter_cells() {
                if let Some(src) = &c.formula {
                    g.install(NodeKey::new(sid, cell), src);
                    xlsx_model::progress::tick();
                }
            }
        }
        g.refresh_spills(wb);
        g
    }

    /// re-resolve every reference after sheets were renamed, reusing the asts of
    /// formula text the rename left alone. `rewritten` are the cells whose
    /// formula text the rename rewrote, whether or not it parses. returns, in
    /// address order, the formula cells whose result the rename can change:
    /// those whose references or defined names now resolve elsewhere, and
    /// those showing the text of a rewritten formula.
    pub fn rename_sheets(
        &mut self,
        wb: &Workbook,
        rewritten: &[(SheetId, CellRef)],
    ) -> Vec<(SheetId, CellRef)> {
        let asts = std::mem::take(&mut self.asts);
        let previous = std::mem::replace(self, Self::build_with(wb, asts));
        let mut seeds = BTreeSet::new();
        let mut text_readers = HashSet::new();
        for (key, node) in &self.deps {
            let resolution = self.sheet_resolution(&self.asts, key.sheet, &node.ast);
            if resolution.shows_formula_text {
                text_readers.insert(*key);
            }
            let Some(old) = previous.deps.get(key) else {
                seeds.insert(*key);
                continue;
            };
            let resolved = previous.sheet_resolution(&self.asts, key.sheet, &old.ast);
            if old.edges != node.edges || resolved.bindings != resolution.bindings {
                seeds.insert(*key);
            }
        }
        let carried = std::mem::take(
            &mut *previous
                .unevaluated
                .lock()
                .unwrap_or_else(|err| err.into_inner()),
        );
        *self
            .unevaluated
            .lock()
            .unwrap_or_else(|err| err.into_inner()) = carried;
        self.adopt_answered(&previous);
        drop(previous);
        for &(sheet, cell) in rewritten {
            let readers = self
                .dependents_of(sheet, cell)
                .map(|(sheet, cell)| NodeKey::new(sheet, cell))
                .filter(|reader| text_readers.contains(reader));
            seeds.extend(readers);
        }
        self.retain_live_asts(wb);
        seeds
            .into_iter()
            .map(|key| (key.sheet, key.cell()))
            .collect()
    }

    /// drop the asts of formula text no cell or defined name holds any more.
    fn retain_live_asts(&self, wb: &Workbook) {
        let live: HashSet<&str> = wb
            .sheets
            .iter()
            .flat_map(|sheet| sheet.iter_cells())
            .filter_map(|(_, cell)| cell.formula.as_deref().map(formula_source))
            .chain(wb.defined_names.iter().map(definition_source))
            .collect();
        self.asts
            .lock()
            .expect("parse cache poisoned")
            .retain(|source, _| live.contains(source.as_str()));
    }

    /// what evaluating `ast` from `owner` resolves by sheet name, through the
    /// bodies of the defined names it reaches, which `asts` parses.
    fn sheet_resolution(
        &self,
        asts: &ParseCache,
        owner: SheetId,
        ast: &Arc<Expr>,
    ) -> SheetResolution {
        let mut resolution = SheetResolution::default();
        let mut expanded = HashSet::new();
        let mut bodies = vec![(owner, Arc::clone(ast))];
        while let Some((owner, body)) = bodies.pop() {
            let mut expressions = vec![&*body];
            while let Some(expression) = expressions.pop() {
                match expression {
                    Expr::Ref { sheet, .. }
                    | Expr::Range { sheet, .. }
                    | Expr::ColumnRange { sheet, .. }
                    | Expr::RowRange { sheet, .. } => {
                        if let Some(name) = sheet {
                            let id = with_folded(name, |key| self.names.get(key)).copied();
                            resolution.bindings.push(SheetBinding::Sheet(id));
                        }
                    }
                    Expr::Name { scope, name } => {
                        if let Some(scope) = scope {
                            let id = with_folded(scope, |key| self.names.get(key)).copied();
                            resolution.bindings.push(SheetBinding::Sheet(id));
                        }
                        let bound = self.defined_name_index(owner, scope, name);
                        resolution.bindings.push(SheetBinding::Name(bound));
                        let Some((sheet, index)) = bound else {
                            continue;
                        };
                        let defined = &self.defined_names[index];
                        let owner = defined.local_sheet.unwrap_or(sheet);
                        if expanded.insert((sheet, index))
                            && let Some(parsed) = self.parse_definition(asts, owner, defined)
                        {
                            bodies.push((owner, parsed));
                        }
                    }
                    Expr::FuncCall { func, args, .. } => {
                        resolution.shows_formula_text |= *func == Some(Func::FormulaText);
                        expressions.extend(args.iter().rev());
                    }
                    Expr::ArrayLiteral { values, .. } => expressions.extend(values.iter().rev()),
                    Expr::RangeJoin { start, end } => {
                        expressions.push(end);
                        expressions.push(start);
                    }
                    Expr::Unary { expr, .. } | Expr::Percent(expr) => expressions.push(expr),
                    Expr::Binary { lhs, rhs, .. } => {
                        expressions.push(rhs);
                        expressions.push(lhs);
                    }
                    Expr::Number(_)
                    | Expr::Literal(_)
                    | Expr::Text(_)
                    | Expr::Bool(_)
                    | Expr::Error(_)
                    | Expr::TableRef { .. } => {}
                }
            }
        }
        resolution
    }

    /// re-derive one node's edges after its formula changed, without touching
    /// the rest of the graph. `None` clears the node (cell no longer a formula).
    pub fn set_formula(&mut self, sheet: SheetId, cell: CellRef, formula: Option<&str>) {
        let key = NodeKey::new(sheet, cell);
        self.uninstall(key);
        if let Some(src) = formula {
            self.install(key, src);
        }
    }

    /// re-index the spill rectangles from the workbook's current extents, which
    /// recalc moves as results grow and shrink.
    pub fn refresh_spills(&mut self, wb: &Workbook) {
        let mut sheets = self.spills_by_sheet.values();
        if sheets.any(|s| s.index.get().is_some()) {
            let mut count = 0;
            let unchanged = wb.sheets.iter().enumerate().all(|(i, sheet)| {
                sheet.array_formulas().all(|(anchor, range)| {
                    let at = NodeKey::new(SheetId(i as u32), anchor);
                    let Some(old) = self.spills.get(&at) else {
                        return range.start == range.end || !self.deps.contains_key(&at);
                    };
                    count += 1;
                    *old == range
                })
            });
            if unchanged && count == self.spills.len() {
                return;
            }
        }
        self.spills.clear();
        self.spills_by_sheet.clear();
        for (index, sheet) in wb.sheets.iter().enumerate() {
            let sid = SheetId(index as u32);
            for (anchor, range) in sheet.array_formulas() {
                self.install_spill(NodeKey::new(sid, anchor), range);
            }
        }
    }

    fn empty() -> Self {
        Self {
            currency_coercion: std::sync::Mutex::new(None),
            names: HashMap::new(),
            defined_names: Vec::new(),
            defined_name_indices: HashMap::new(),
            tables: HashMap::new(),
            deps: HashMap::new(),
            by_sheet: HashMap::new(),
            volatile: HashSet::new(),
            spills: HashMap::new(),
            spills_by_sheet: HashMap::new(),
            asts: ParseCache::default(),
            unevaluated: std::sync::Mutex::default(),
            answered: std::sync::Mutex::default(),
        }
    }

    fn install_spill(&mut self, key: NodeKey, range: CellRange) {
        if range.start != range.end && self.deps.contains_key(&key) {
            self.spills.insert(key, range);
            self.spills_by_sheet
                .entry(key.sheet)
                .or_default()
                .edges_mut()
                .push((key, range));
        }
    }

    pub(crate) fn sheet_spills(
        &self,
        sheet: SheetId,
    ) -> impl ExactSizeIterator<Item = (CellRef, CellRange)> {
        let spills = self.spills_by_sheet.get(&sheet);
        let entries = spills.map(|s| s.edges.as_slice()).unwrap_or_default();
        entries.iter().map(|(at, range)| (at.cell(), *range))
    }

    /// each array anchor on `sheet` whose rectangle a read of `range` touches, once.
    pub(crate) fn spill_reads(
        &self,
        sheet: SheetId,
        range: CellRange,
    ) -> impl Iterator<Item = SpillRead<'_>> {
        self.spills_by_sheet
            .get(&sheet)
            .into_iter()
            .flat_map(move |s| s.lookup(SpillIndex::build).reads(range))
    }

    #[doc(hidden)]
    pub fn spill_anchors(&self, sheet: SheetId, range: CellRange) -> impl Iterator<Item = CellRef> {
        self.spill_reads(sheet, range)
            .flat_map(|read| match read {
                SpillRead::One(spill) => std::slice::from_ref(spill),
                SpillRead::Run(_, entries, span) => &entries[span],
            })
            .map(|s| CellRef::new(s.anchor.1, s.anchor.2))
    }

    #[cfg(test)]
    pub(crate) fn spill_sources(
        &self,
        sheet: SheetId,
        range: CellRange,
    ) -> impl Iterator<Item = (SheetId, CellRef)> + '_ {
        self.spills_by_sheet
            .get(&sheet)
            .into_iter()
            .flat_map(|s| &s.edges)
            .filter(move |(_, spill)| {
                SPILL_CHECKS.set(SPILL_CHECKS.get() + 1);
                spill.overlaps(&range)
            })
            .map(|(anchor, _)| (anchor.sheet, anchor.cell()))
    }

    /// the rectangle the graph knows an anchor to spill over, if it spans more
    /// than its own cell.
    pub(crate) fn spill_of(&self, sheet: SheetId, anchor: CellRef) -> Option<CellRange> {
        self.spills.get(&NodeKey::new(sheet, anchor)).copied()
    }

    /// formula cells that read any cell of `range` on `sheet`; may contain
    /// duplicates.
    pub(crate) fn readers_of_range(
        &self,
        sheet: SheetId,
        range: CellRange,
    ) -> impl Iterator<Item = (SheetId, CellRef)> + '_ {
        self.by_sheet
            .get(&sheet)
            .into_iter()
            .flat_map(|sheet| &sheet.edges)
            .filter(move |(read, _)| read.overlaps(&range))
            .map(|(_, node)| (node.sheet, node.cell()))
    }

    pub(crate) fn has_spilled_cells(&self, sheet: SheetId, range: CellRange) -> bool {
        self.spills_by_sheet
            .get(&sheet)
            .into_iter()
            .flat_map(|s| &s.edges)
            .any(|(_, spill)| spill.start != spill.end && spill.overlaps(&range))
    }

    pub(crate) fn is_volatile_cell(&self, sheet: SheetId, cell: CellRef) -> bool {
        self.volatile.contains(&NodeKey::new(sheet, cell))
    }

    /// coarse invalidation for a sheet insert: ids shift, so rebuild wholesale.
    pub fn add_sheet(&mut self, wb: &Workbook) {
        *self = Self::build(wb);
    }

    /// coarse invalidation for a sheet removal: ids shift, so rebuild wholesale.
    pub fn remove_sheet(&mut self, wb: &Workbook) {
        *self = Self::build(wb);
    }

    /// every stored edge as `(range's sheet, range, dependent cell)`.
    pub(crate) fn edges(
        &self,
    ) -> impl Iterator<Item = (SheetId, CellRange, SheetId, CellRef)> + '_ {
        self.by_sheet.iter().flat_map(|(&sheet, readers)| {
            readers
                .edges
                .iter()
                .map(move |(range, node)| (sheet, *range, node.sheet, node.cell()))
        })
    }

    /// formula cells that directly read `cell` on `sheet`; may contain
    /// duplicates, callers dedup.
    pub fn dependents_of(
        &self,
        sheet: SheetId,
        cell: CellRef,
    ) -> impl Iterator<Item = (SheetId, CellRef)> + '_ {
        let target = CellRef::new(cell.row, cell.col);
        let anchor = NodeKey::new(sheet, cell);
        let spill = self.spills.get(&anchor).copied();
        self.by_sheet
            .get(&sheet)
            .into_iter()
            .flat_map(|sheet| &sheet.edges)
            .filter(move |(range, node)| {
                #[cfg(test)]
                READER_CHECKS.with_borrow_mut(|checks| checks.probes += 1);
                range.contains(target)
                    || (*node != anchor && spill.is_some_and(|spill| range.overlaps(&spill)))
            })
            .map(|(_, node)| (node.sheet, node.cell()))
    }

    /// an index over the reverse edges into `sheet` that answers
    /// [`Self::dependents_of`] without scanning every edge of the sheet.
    pub(crate) fn reader_index(&self, sheet: SheetId) -> ReaderIndex<'_> {
        let edges = self.by_sheet.get(&sheet);
        ReaderIndex {
            graph: self,
            sheet,
            lookup: edges.map(|s| s.lookup(ReaderLookup::build)),
            remaining: None,
        }
    }
}

impl ReaderLookup {
    fn build(edges: &[(CellRange, NodeKey)]) -> Self {
        let mut index = Self {
            edge_count: edges.len(),
            ..Self::default()
        };
        for &(range, node) in edges {
            let (first, last) = (range.start.row / BAND_ROWS, range.end.row / BAND_ROWS);
            if range.start.row == range.end.row && range.start.col == range.end.col {
                let at = (range.start.row, range.start.col);
                index.cells.entry(at).or_default().push(node);
            } else if last - first < MAX_RANGE_BANDS {
                index.bands.entry(first).or_default().push((range, node));
            } else {
                let at = index.tall.len();
                index.tall.push((range, node));
                let (first, last) = (
                    range.start.col / BLOCK_COLUMNS,
                    range.end.col / BLOCK_COLUMNS,
                );
                if range.end.col - range.start.col < BLOCK_COLUMNS {
                    for col in range.start.col..=range.end.col {
                        index.tall_columns.entry(col).or_default().push(at);
                    }
                } else if last - first < MAX_TALL_BLOCKS {
                    for block in first..=last {
                        index.tall_blocks.entry(block).or_default().push(at);
                    }
                } else {
                    index.wide.push(at);
                }
            }
        }
        index
    }
}

impl DepGraph {
    /// whether a cell is a (parseable) formula node.
    pub fn is_formula(&self, sheet: SheetId, cell: CellRef) -> bool {
        self.deps.contains_key(&NodeKey::new(sheet, cell))
    }

    /// every formula cell, in unspecified order.
    pub fn formula_cells(&self) -> impl Iterator<Item = (SheetId, CellRef)> + '_ {
        self.deps.keys().map(|k| (k.sheet, k.cell()))
    }

    /// the formula cells left unevaluated, in address order.
    pub fn unevaluated_cells(&self) -> Vec<UnevaluatedCell> {
        self.unevaluated
            .lock()
            .unwrap_or_else(|err| err.into_inner())
            .iter()
            .filter(|(key, _)| self.deps.contains_key(*key))
            .map(|(key, gap)| UnevaluatedCell {
                sheet: key.sheet,
                cell: key.cell(),
                functions: gap.functions.clone(),
            })
            .collect()
    }

    /// forgets every cell marked unevaluated, as a build starts.
    pub fn clear_unevaluated(&self) {
        self.unevaluated
            .lock()
            .unwrap_or_else(|err| err.into_inner())
            .clear();
    }

    /// marks cells unevaluated, for a graph built over values earlier recalcs
    /// left so.
    pub fn assume_unevaluated(&self, cells: impl IntoIterator<Item = UnevaluatedCell>) {
        let mut unevaluated = self
            .unevaluated
            .lock()
            .unwrap_or_else(|err| err.into_inner());
        for cell in cells {
            unevaluated.insert(
                NodeKey::new(cell.sheet, cell.cell),
                Gap {
                    functions: cell.functions,
                    iterative: false,
                },
            );
        }
    }

    /// takes over what `other`, a graph over the same cells, holds as
    /// unevaluated.
    pub fn adopt_unevaluated(&self, other: &DepGraph) {
        let adopted = other
            .unevaluated
            .lock()
            .unwrap_or_else(|err| err.into_inner())
            .clone();
        self.unevaluated
            .lock()
            .unwrap_or_else(|err| err.into_inner())
            .extend(adopted);
        self.adopt_answered(other);
    }

    pub(crate) fn adopt_answered(&self, other: &DepGraph) {
        let adopted = other
            .answered
            .lock()
            .unwrap_or_else(|err| err.into_inner())
            .clone();
        self.answered
            .lock()
            .unwrap_or_else(|err| err.into_inner())
            .extend(adopted);
    }

    /// what a recalc wrote for `cell` when an unknown function reached it and
    /// it held no value of excel's, if it did.
    pub(crate) fn answered(&self, sheet: SheetId, cell: CellRef) -> Option<Answer> {
        self.answered
            .lock()
            .unwrap_or_else(|err| err.into_inner())
            .get(&NodeKey::new(sheet, cell))
            .cloned()
    }

    /// records what a recalc wrote for such a cell, or that it wrote nothing
    /// of the kind.
    pub(crate) fn set_answered(&self, sheet: SheetId, cell: CellRef, answer: Option<Answer>) {
        let mut answered = self.answered.lock().unwrap_or_else(|err| err.into_inner());
        let key = NodeKey::new(sheet, cell);
        match answer {
            Some(answer) => {
                answered.insert(key, answer);
            }
            None => {
                answered.remove(&key);
            }
        }
    }

    /// moves every answer as an edit moved its cell and rewrote its formula:
    /// `map` says where each goes and what its formula now reads, or `None`
    /// when the edit took it away.
    pub fn rebase_answered(
        &self,
        mut map: impl FnMut(SheetId, CellRef, &str) -> Option<(SheetId, CellRef, String)>,
    ) {
        let mut answered = self.answered.lock().unwrap_or_else(|err| err.into_inner());
        *answered = std::mem::take(&mut *answered)
            .into_iter()
            .filter_map(|(key, answer)| {
                let (sheet, cell, formula) = map(key.sheet, key.cell(), &answer.formula)?;
                let value = answer.value;
                Some((NodeKey::new(sheet, cell), Answer { formula, value }))
            })
            .collect();
    }

    /// a move wrote each `(sheet, from, to, formula)`: `to` holds `from`'s
    /// formula as `formula` now, and answers as `from` did or not at all. `from`
    /// keeps its answer, so undoing the move finds it. every answer is read
    /// before any is written, as a move's source and target may overlap.
    pub fn carry_answers(&self, moves: &[(SheetId, CellRef, CellRef, String)]) {
        let mut answered = self.answered.lock().unwrap_or_else(|err| err.into_inner());
        let carried: Vec<_> = moves
            .iter()
            .map(|(sheet, from, to, formula)| {
                let value = answered
                    .get(&NodeKey::new(*sheet, *from))
                    .map(|answer| answer.value.clone());
                (NodeKey::new(*sheet, *to), formula, value)
            })
            .collect();
        for (to, formula, value) in carried {
            match value {
                Some(value) => {
                    let formula = formula.clone();
                    answered.insert(to, Answer { formula, value });
                }
                None => {
                    answered.remove(&to);
                }
            }
        }
    }

    pub(crate) fn is_iterative_gap(&self, sheet: SheetId, cell: CellRef) -> bool {
        self.unevaluated
            .lock()
            .unwrap_or_else(|err| err.into_inner())
            .get(&NodeKey::new(sheet, cell))
            .is_some_and(|gap| gap.iterative)
    }

    /// the functions `cell` is held unevaluated with, if it is.
    pub(crate) fn unevaluated_functions(
        &self,
        sheet: SheetId,
        cell: CellRef,
    ) -> Option<Vec<String>> {
        self.unevaluated
            .lock()
            .unwrap_or_else(|err| err.into_inner())
            .get(&NodeKey::new(sheet, cell))
            .map(|gap| gap.functions.clone())
    }

    pub(crate) fn set_unevaluated(&self, sheet: SheetId, cell: CellRef, gap: Option<Gap>) {
        let mut unevaluated = self
            .unevaluated
            .lock()
            .unwrap_or_else(|err| err.into_inner());
        let key = NodeKey::new(sheet, cell);
        match gap {
            Some(gap) => {
                unevaluated.insert(key, gap);
            }
            None => {
                unevaluated.remove(&key);
            }
        }
    }

    /// every volatile formula cell, in unspecified order.
    pub fn volatile_cells(&self) -> impl Iterator<Item = (SheetId, CellRef)> + '_ {
        self.volatile.iter().map(|k| (k.sheet, k.cell()))
    }

    /// removes the last edge of the lowest node that has one, from both indexes.
    #[cfg(feature = "test-counters")]
    #[doc(hidden)]
    pub fn drop_one_edge(&mut self) -> bool {
        let Some((&key, entry)) = self
            .deps
            .iter_mut()
            .filter(|(_, entry)| !entry.edges.is_empty())
            .min_by_key(|(key, _)| **key)
        else {
            return false;
        };
        let Some((sheet, range)) = entry.edges.pop() else {
            return false;
        };
        if let Some(readers) = self.by_sheet.get_mut(&sheet)
            && let Some(index) = readers.edges.iter().position(|&read| read == (range, key))
        {
            readers.edges_mut().remove(index);
        }
        true
    }

    /// the first part differing from `other`; spills, answers and currency only when `evaluated`.
    #[cfg(feature = "test-counters")]
    #[doc(hidden)]
    pub fn structural_difference(&self, other: &Self, evaluated: bool) -> Option<&'static str> {
        let nodes = self.deps.len() != other.deps.len()
            || self.deps.iter().any(|(key, entry)| {
                other
                    .deps
                    .get(key)
                    .is_none_or(|found| found.edges != entry.edges || *found.ast != *entry.ast)
            });
        let answers = *self.answered.lock().unwrap_or_else(|err| err.into_inner())
            != *other.answered.lock().unwrap_or_else(|err| err.into_inner());
        let currency = *self
            .currency_coercion
            .lock()
            .unwrap_or_else(|err| err.into_inner())
            != *other
                .currency_coercion
                .lock()
                .unwrap_or_else(|err| err.into_inner());
        [
            ("sheet names", self.names != other.names),
            (
                "defined names",
                self.defined_names != other.defined_names
                    || self.defined_name_indices != other.defined_name_indices,
            ),
            ("tables", self.tables != other.tables),
            ("nodes", nodes),
            ("reverse edges", self.by_sheet != other.by_sheet),
            ("volatile cells", self.volatile != other.volatile),
            (
                "spills",
                evaluated
                    && (self.spills != other.spills
                        || self.spills_by_sheet != other.spills_by_sheet),
            ),
            ("answers", evaluated && answers),
            ("currency evidence", evaluated && currency),
        ]
        .into_iter()
        .find_map(|(part, differs)| differs.then_some(part))
    }

    /// parsed asts shared with `engine::run_recalc` evaluation.
    pub(crate) fn asts(&self) -> &ParseCache {
        &self.asts
    }

    fn is_sheet_span(&self, owner: SheetId, first: &str, last: &str) -> bool {
        with_folded(first, |key| self.names.contains_key(key))
            && with_folded(last, |key| self.names.contains_key(key))
            && self.defined_name(owner, first).is_none()
    }

    fn parse_formula(&self, owner: SheetId, source: &str) -> Option<Arc<Expr>> {
        parse_cached(&self.asts, source, &|first, last| {
            self.is_sheet_span(owner, first, last)
        })
    }

    fn parse_definition(
        &self,
        asts: &ParseCache,
        owner: SheetId,
        defined: &DefinedName,
    ) -> Option<Arc<Expr>> {
        parse_definition_cached(asts, definition_source(defined), &|first, last| {
            self.is_sheet_span(owner, first, last)
        })
    }

    /// the node's parsed ast; `None` when the cell carries no (parseable)
    /// formula.
    pub(crate) fn ast(&self, sheet: SheetId, cell: CellRef) -> Option<Arc<Expr>> {
        self.deps
            .get(&NodeKey::new(sheet, cell))
            .map(|n| Arc::clone(&n.ast))
    }

    /// parse a formula and register its edges + volatility. no-op on parse error.
    fn install(&mut self, key: NodeKey, src: &str) {
        let Some(expr) = self.parse_formula(key.sheet, formula_source(src)) else {
            return;
        };
        let edges = self.resolve_edges(key, &expr);
        for (sid, range) in &edges {
            self.by_sheet
                .entry(*sid)
                .or_default()
                .edges_mut()
                .push((*range, key));
        }
        if self.is_volatile(key.sheet, &expr) {
            self.volatile.insert(key);
        }
        self.deps.insert(key, NodeEntry { ast: expr, edges });
    }

    /// drop a node's edges from every index it appears in.
    fn uninstall(&mut self, key: NodeKey) {
        if let Some(entry) = self.deps.remove(&key) {
            for (sid, _) in &entry.edges {
                if let Some(list) = self.by_sheet.get_mut(sid) {
                    list.edges_mut().retain(|(_, node)| *node != key);
                }
            }
        }
        self.volatile.remove(&key);
        if self.spills.remove(&key).is_some()
            && let Some(anchors) = self.spills_by_sheet.get_mut(&key.sheet)
        {
            anchors.edges_mut().retain(|(anchor, _)| *anchor != key);
        }
    }

    /// resolve refs to concrete sheet ids; unqualified refs bind to the owning
    /// sheet, unknown sheet names drop the edge.
    fn resolve_edges(&self, owner: NodeKey, expr: &Expr) -> Vec<(SheetId, CellRange)> {
        let mut out = Vec::new();
        let mut seen = HashSet::new();
        self.add_references(owner.sheet, expr, &mut out, &mut seen);
        self.add_defined_name_references(owner, expr, &mut out, &mut seen);
        self.add_table_references(owner, expr, &mut out, &mut seen);
        out
    }

    /// edges for the structured references a formula reads, resolved against
    /// the workbook's tables; `#This Row` binds to the owning cell's row.
    fn add_table_references(
        &self,
        owner: NodeKey,
        expr: &Expr,
        out: &mut Vec<(SheetId, CellRange)>,
        seen: &mut HashSet<(SheetId, u32, u32, u32, u32)>,
    ) {
        let mut uses = Vec::new();
        push_table_uses(expr, &mut uses);
        for (name, spec) in uses {
            let Some(table) = with_folded(name, |key| self.tables.get(key)) else {
                continue;
            };
            let Ok(range) = table_rect(table, spec, Some(owner.cell())) else {
                continue;
            };
            let key = (
                table.sheet,
                range.start.row,
                range.start.col,
                range.end.row,
                range.end.col,
            );
            if seen.insert(key) {
                out.push((table.sheet, range));
            }
        }
    }

    fn add_references(
        &self,
        owner: SheetId,
        expr: &Expr,
        out: &mut Vec<(SheetId, CellRange)>,
        seen: &mut HashSet<(SheetId, u32, u32, u32, u32)>,
    ) {
        for (sheet, range) in references(expr) {
            let sid = match sheet {
                None => owner,
                Some(name) => match with_folded(&name, |key| self.names.get(key)) {
                    Some(id) => *id,
                    None => continue,
                },
            };
            let key = (
                sid,
                range.start.row,
                range.start.col,
                range.end.row,
                range.end.col,
            );
            if seen.insert(key) {
                out.push((sid, range));
            }
        }
    }

    fn add_defined_name_references(
        &self,
        node: NodeKey,
        expr: &Expr,
        out: &mut Vec<(SheetId, CellRange)>,
        seen: &mut HashSet<(SheetId, u32, u32, u32, u32)>,
    ) {
        let mut pending = Vec::new();
        push_defined_name_uses(node.sheet, expr, &mut pending);
        let mut expanded = HashSet::new();
        while let Some((owner, scope, name, placed)) = pending.pop() {
            let Some((lookup_sheet, defined)) = self.resolve_defined_name(owner, &scope, &name)
            else {
                continue;
            };
            let key = (lookup_sheet, name.to_ascii_lowercase(), placed);
            if !expanded.insert(key) {
                continue;
            }
            let definition_sheet = defined.local_sheet.unwrap_or(lookup_sheet);
            let Some(expression) = self.parse_definition(&self.asts, definition_sheet, defined)
            else {
                continue;
            };
            let mut places = Vec::new();
            let reads = definition_reads(definition_sheet, &expression, placed, &mut places);
            for read in &reads {
                self.add_references(definition_sheet, read, out, seen);
            }
            // a name's body reads structured references of its own
            for read in &reads {
                self.add_table_references(node, read, out, seen);
            }
            for read in &reads {
                push_defined_name_uses(definition_sheet, read, &mut pending);
            }
            pending.extend(places);
        }
    }

    fn resolve_defined_name<'a>(
        &'a self,
        owner: SheetId,
        scope: &Option<String>,
        name: &str,
    ) -> Option<(SheetId, &'a DefinedName)> {
        let (lookup_sheet, index) = self.defined_name_index(owner, scope, name)?;
        Some((lookup_sheet, &self.defined_names[index]))
    }

    /// what `Workbook::defined_name` finds among the names snapshot at build,
    /// through the index instead of a scan.
    pub(crate) fn defined_name(&self, sheet: SheetId, name: &str) -> Option<&DefinedName> {
        let (_, index) = self.defined_name_index(sheet, &None, name)?;
        self.defined_names.get(index)
    }

    /// whether the names snapshot at build are still `names`.
    pub(crate) fn names_match(&self, names: &[DefinedName]) -> bool {
        self.defined_names == names
    }

    /// the sheet a name's lookup resolves against, and the definition it binds.
    fn defined_name_index(
        &self,
        owner: SheetId,
        scope: &Option<String>,
        name: &str,
    ) -> Option<(SheetId, usize)> {
        let lookup_sheet = match scope {
            Some(scope) => *with_folded(scope, |key| self.names.get(key))?,
            None => owner,
        };
        let (local, name) = match name.strip_prefix("[0]!") {
            Some(name) => (None, name),
            None => (Some(lookup_sheet), name),
        };
        let normalized = name.to_ascii_lowercase();
        let index = self
            .defined_name_indices
            .get(&(local, normalized.clone()))
            .or_else(|| self.defined_name_indices.get(&(None, normalized)))?;
        Some((lookup_sheet, *index))
    }

    /// the uncomputable functions the formula at `cell` may call, directly or
    /// through a defined name, in any branch, sorted.
    pub(crate) fn uncomputable_calls_at(&self, sheet: SheetId, cell: CellRef) -> Vec<String> {
        self.deps
            .get(&NodeKey::new(sheet, cell))
            .filter(|entry| crate::functions::sheets_value(&entry.ast).is_none())
            .map_or_else(Vec::new, |entry| self.uncomputable_calls(sheet, &entry.ast))
    }

    fn uncomputable_calls(&self, owner: SheetId, expr: &Expr) -> Vec<String> {
        let mut found = BTreeSet::new();
        let mut pending = Vec::new();
        push_uncomputable_calls(owner, expr, &mut found, &mut pending);
        let mut expanded = HashSet::new();
        while let Some((owner, scope, name, _)) = pending.pop() {
            let Some((lookup_sheet, defined)) = self.resolve_defined_name(owner, &scope, &name)
            else {
                continue;
            };
            if !expanded.insert((lookup_sheet, name.to_ascii_lowercase())) {
                continue;
            }
            let definition_sheet = defined.local_sheet.unwrap_or(lookup_sheet);
            let Some(expression) = self.parse_definition(&self.asts, definition_sheet, defined)
            else {
                continue;
            };
            push_uncomputable_calls(definition_sheet, &expression, &mut found, &mut pending);
        }
        found.into_iter().collect()
    }

    fn is_volatile(&self, owner: SheetId, expr: &Expr) -> bool {
        let mut pending = Vec::new();
        if push_volatile_name_uses(owner, expr, &mut pending) {
            return true;
        }
        let mut expanded = HashSet::new();
        while let Some((owner, scope, name, _)) = pending.pop() {
            let Some((lookup_sheet, defined)) = self.resolve_defined_name(owner, &scope, &name)
            else {
                continue;
            };
            let key = (lookup_sheet, name.to_ascii_lowercase());
            if !expanded.insert(key) {
                continue;
            }
            let definition_sheet = defined.local_sheet.unwrap_or(lookup_sheet);
            let Some(expression) = self.parse_definition(&self.asts, definition_sheet, defined)
            else {
                continue;
            };
            if push_volatile_name_uses(definition_sheet, &expression, &mut pending) {
                return true;
            }
        }
        false
    }
}

#[cfg(test)]
impl DepGraph {
    pub(crate) fn assert_matches(&self, other: &Self) {
        let Self {
            names,
            defined_names,
            defined_name_indices,
            tables,
            deps,
            by_sheet,
            volatile,
            spills,
            spills_by_sheet,
            asts,
            ..
        } = self;
        let Self {
            names: other_names,
            defined_names: other_defined_names,
            defined_name_indices: other_defined_name_indices,
            tables: other_tables,
            deps: other_deps,
            by_sheet: other_by_sheet,
            volatile: other_volatile,
            spills: other_spills,
            spills_by_sheet: other_spills_by_sheet,
            asts: other_asts,
            ..
        } = other;
        assert_eq!(names, other_names);
        assert_eq!(defined_names, other_defined_names);
        assert_eq!(defined_name_indices, other_defined_name_indices);
        assert_eq!(tables, other_tables);
        assert_eq!(by_sheet, other_by_sheet);
        assert_eq!(volatile, other_volatile);
        assert_eq!(spills, other_spills);
        assert_eq!(spills_by_sheet, other_spills_by_sheet);
        assert_eq!(deps.len(), other_deps.len());
        for (key, NodeEntry { ast, edges }) in deps {
            let NodeEntry {
                ast: other_ast,
                edges: other_edges,
            } = &other_deps[key];
            assert_eq!(edges, other_edges);
            assert_expr_matches(ast, other_ast);
        }
        let asts = asts.lock().expect("parse cache poisoned");
        let other_asts = other_asts.lock().expect("parse cache poisoned");
        assert_eq!(asts.len(), other_asts.len());
        for (source, ast) in asts.iter() {
            assert_expr_matches(ast, &other_asts[source]);
        }
    }
}

#[cfg(test)]
fn assert_expr_matches(actual: &Expr, expected: &Expr) {
    let mut pending = vec![(actual, expected)];
    while let Some((actual, expected)) = pending.pop() {
        match (actual, expected) {
            (Expr::Number(actual), Expr::Number(expected)) => {
                assert_eq!(actual.to_bits(), expected.to_bits());
            }
            (Expr::Literal(actual), Expr::Literal(expected)) => {
                if let (
                    xlsx_model::CellValue::Number { value: actual },
                    xlsx_model::CellValue::Number { value: expected },
                ) = (actual, expected)
                {
                    assert_eq!(actual.to_bits(), expected.to_bits());
                } else {
                    assert_eq!(actual, expected);
                }
            }
            (
                Expr::ArrayLiteral { cols, values },
                Expr::ArrayLiteral {
                    cols: other_cols,
                    values: other_values,
                },
            ) => {
                assert_eq!(cols, other_cols);
                assert_eq!(values.len(), other_values.len());
                pending.extend(values.iter().zip(other_values));
            }
            (
                Expr::Unary { op, expr },
                Expr::Unary {
                    op: other_op,
                    expr: other_expr,
                },
            ) => {
                assert_eq!(op, other_op);
                pending.push((expr, other_expr));
            }
            (
                Expr::Binary { op, lhs, rhs },
                Expr::Binary {
                    op: other_op,
                    lhs: other_lhs,
                    rhs: other_rhs,
                },
            ) => {
                assert_eq!(op, other_op);
                pending.push((rhs, other_rhs));
                pending.push((lhs, other_lhs));
            }
            (Expr::Percent(expr), Expr::Percent(other_expr)) => {
                pending.push((expr, other_expr));
            }
            (
                Expr::RangeJoin { start, end },
                Expr::RangeJoin {
                    start: other_start,
                    end: other_end,
                },
            ) => {
                pending.push((end, other_end));
                pending.push((start, other_start));
            }
            (
                Expr::FuncCall { name, func, args },
                Expr::FuncCall {
                    name: other_name,
                    func: other_func,
                    args: other_args,
                },
            ) => {
                assert_eq!(name, other_name);
                assert_eq!(func, other_func);
                assert_eq!(args.len(), other_args.len());
                pending.extend(args.iter().zip(other_args));
            }
            (Expr::Text(_), Expr::Text(_))
            | (Expr::Bool(_), Expr::Bool(_))
            | (Expr::Error(_), Expr::Error(_))
            | (Expr::Ref { .. }, Expr::Ref { .. })
            | (Expr::Range { .. }, Expr::Range { .. })
            | (Expr::ColumnRange { .. }, Expr::ColumnRange { .. })
            | (Expr::RowRange { .. }, Expr::RowRange { .. })
            | (Expr::TableRef { .. }, Expr::TableRef { .. })
            | (Expr::Name { .. }, Expr::Name { .. }) => assert_eq!(actual, expected),
            _ => panic!("different expressions: {actual:?} and {expected:?}"),
        }
    }
}

fn push_table_uses<'a>(expr: &'a Expr, uses: &mut Vec<(&'a str, &'a TableSpec)>) {
    let mut expressions = vec![expr];
    while let Some(expression) = expressions.pop() {
        match expression {
            Expr::TableRef { table, spec } => uses.push((table.as_str(), spec)),
            Expr::ArrayLiteral { values, .. } => expressions.extend(values),
            Expr::RangeJoin { start, end } => {
                expressions.push(end);
                expressions.push(start);
            }
            Expr::Unary { expr, .. } | Expr::Percent(expr) => expressions.push(expr),
            Expr::Binary { lhs, rhs, .. } => {
                expressions.push(rhs);
                expressions.push(lhs);
            }
            Expr::FuncCall { name, args, .. } => expressions.extend(
                args.iter()
                    .enumerate()
                    .rev()
                    .filter(|(index, arg)| !positional_argument(name, *index, arg))
                    .map(|(_, arg)| arg),
            ),
            _ => {}
        }
    }
}

/// the sheet a name is used from, its scope and text, and whether only the
/// place it designates is read.
type DefinedNameUse = (SheetId, Option<String>, String, bool);

/// what a name's definition reads: all of it, or only what its place hangs on,
/// with the names it takes its place from in `places`.
fn definition_reads<'e>(
    owner: SheetId,
    expression: &'e Expr,
    placed: bool,
    places: &mut Vec<DefinedNameUse>,
) -> Vec<&'e Expr> {
    if !placed {
        return vec![expression];
    }
    let (mut inputs, mut names) = (Vec::new(), Vec::new());
    place_inputs(expression, &mut inputs, &mut names);
    for (scope, name) in names {
        places.push((owner, scope.clone(), name.to_owned(), true));
    }
    inputs
}

fn push_defined_name_uses(owner: SheetId, expr: &Expr, pending: &mut Vec<DefinedNameUse>) {
    let mut expressions = vec![expr];
    let mut uses = Vec::new();
    while let Some(expression) = expressions.pop() {
        match expression {
            Expr::Name { scope, name } => uses.push((owner, scope.clone(), name.clone(), false)),
            Expr::Literal(_) => {}
            Expr::ArrayLiteral { values, .. } => expressions.extend(values),
            Expr::RangeJoin { start, end } => {
                expressions.push(end);
                expressions.push(start);
            }
            Expr::Unary { expr, .. } | Expr::Percent(expr) => expressions.push(expr),
            Expr::Binary { lhs, rhs, .. } => {
                expressions.push(rhs);
                expressions.push(lhs);
            }
            Expr::FuncCall { name, args, .. } => {
                for (index, arg) in args.iter().enumerate().rev() {
                    if !positional_argument(name, index, arg) {
                        expressions.push(arg);
                    } else if let Expr::Name { scope, name } = arg {
                        uses.push((owner, scope.clone(), name.clone(), true));
                    }
                }
            }
            Expr::Number(_)
            | Expr::Text(_)
            | Expr::Bool(_)
            | Expr::Error(_)
            | Expr::Ref { .. }
            | Expr::Range { .. }
            | Expr::TableRef { .. }
            | Expr::ColumnRange { .. }
            | Expr::RowRange { .. } => {}
        }
    }
    pending.extend(uses.into_iter().rev());
}

fn push_uncomputable_calls(
    owner: SheetId,
    expr: &Expr,
    found: &mut BTreeSet<String>,
    pending: &mut Vec<DefinedNameUse>,
) {
    let mut expressions = vec![expr];
    while let Some(expression) = expressions.pop() {
        match expression {
            Expr::FuncCall { name, func, args } => {
                if func.is_none()
                    && let Some(name) = crate::functions::unanswerable(name)
                {
                    found.insert(name);
                }
                expressions.extend(args);
            }
            Expr::Name { scope, name } => {
                pending.push((owner, scope.clone(), name.clone(), false));
            }
            Expr::ArrayLiteral { values, .. } => expressions.extend(values),
            Expr::RangeJoin { start, end } => {
                expressions.push(end);
                expressions.push(start);
            }
            Expr::Unary { expr, .. } | Expr::Percent(expr) => expressions.push(expr),
            Expr::Binary { lhs, rhs, .. } => {
                expressions.push(rhs);
                expressions.push(lhs);
            }
            Expr::Literal(_)
            | Expr::Number(_)
            | Expr::Text(_)
            | Expr::Bool(_)
            | Expr::Error(_)
            | Expr::Ref { .. }
            | Expr::Range { .. }
            | Expr::TableRef { .. }
            | Expr::ColumnRange { .. }
            | Expr::RowRange { .. } => {}
        }
    }
}

fn push_volatile_name_uses(owner: SheetId, expr: &Expr, pending: &mut Vec<DefinedNameUse>) -> bool {
    let mut expressions = vec![expr];
    let mut uses = Vec::new();
    while let Some(expression) = expressions.pop() {
        match expression {
            Expr::FuncCall { name, args, .. } => {
                let upper = crate::functions::bare_name(name).to_ascii_uppercase();
                if VOLATILE_FNS.contains(&upper.as_str())
                    || (upper == "OFFSET" && offset_target(args).is_none())
                {
                    return true;
                }
                expressions.extend(args.iter().rev());
            }
            Expr::Name { scope, name } => uses.push((owner, scope.clone(), name.clone(), false)),
            Expr::Literal(_) => {}
            Expr::ArrayLiteral { values, .. } => expressions.extend(values),
            Expr::RangeJoin { start, end } => {
                // a span the source cannot bound would under-report, so the
                // formula recomputes every pass instead
                if range_join_span(start, end).is_none() {
                    return true;
                }
                expressions.push(end);
                expressions.push(start);
            }
            Expr::Unary { expr, .. } | Expr::Percent(expr) => expressions.push(expr),
            Expr::Binary { lhs, rhs, .. } => {
                expressions.push(rhs);
                expressions.push(lhs);
            }
            Expr::Number(_)
            | Expr::Text(_)
            | Expr::Bool(_)
            | Expr::Error(_)
            | Expr::Ref { .. }
            | Expr::Range { .. }
            | Expr::TableRef { .. }
            | Expr::ColumnRange { .. }
            | Expr::RowRange { .. } => {}
        }
    }
    pending.extend(uses.into_iter().rev());
    false
}

#[cfg(test)]
mod tests {
    use super::*;
    use xlsx_model::{Cell, CellValue, Sheet};

    fn a1(s: &str) -> CellRef {
        CellRef::parse_a1(s).unwrap()
    }

    fn formula_cell(f: &str) -> Cell {
        Cell {
            value: CellValue::Empty,
            formula: Some(f.to_string()),
            style: None,
        }
    }

    /// workbook with two sheets; caller populates cells.
    fn wb2() -> Workbook {
        let mut wb = Workbook::default();
        wb.sheets.push(Sheet::new("Sheet1"));
        wb.sheets.push(Sheet::new("Data"));
        wb
    }

    fn deps_a1(g: &DepGraph, sheet: &str, cell: &str, wb: &Workbook) -> Vec<String> {
        let sid = wb.sheet_by_name(sheet).unwrap().0;
        let mut out: Vec<String> = g
            .dependents_of(sid, a1(cell))
            .map(|(s, c)| format!("{}!{}", wb.sheet(s).unwrap().name, c.to_a1()))
            .collect();
        out.sort();
        out
    }

    #[test]
    fn with_folded_matches_to_lowercase() {
        let mixed = "Ab".repeat(100);
        for name in [
            "",
            "A",
            &mixed[..63],
            &mixed[..64],
            &mixed[..65],
            mixed.as_str(),
            "Sheet 12.Q4_Total",
            "İstanbul",
            "K",
            "ẞ",
            "ΑΣ",
            "年度",
        ] {
            let folded = with_folded(name, str::to_owned);
            assert_eq!(folded, name.to_lowercase(), "{name:?}");
        }
    }

    #[test]
    fn reader_index_answers_like_the_edge_scan() {
        let mut wb = wb2();
        let sheet = wb.sheet_mut(SheetId(0)).unwrap();
        for (cell, formula) in [
            ("C1", "A1+A2"),
            ("C2", "SUM(A1:B3)"),
            ("C3", "SUM(A10:A90)"),
            ("C4", "SUM(A15:A17)"),
            ("C5", "SUM(A1:A300)"),
            ("C6", "SUM(A:A)"),
            ("C7", "SUM(2:3)"),
            ("C8", "A1+A1"),
            ("C9", "Data!A1"),
            ("D1", "SUM(A250:B300)"),
            ("D2", "SUM(A1:A256)"),
            ("D3", "SUM(A1:A257)"),
            ("D4", "SUM($A$33:$B$48)"),
            ("D5", "SUM(A1:H300)+SUM(A1:AX300)+SUM(1:300)"),
            ("D6", "SUM(BL1:BR300)+SUM(A290:A301)+A300"),
            (
                "D7",
                "SUM(O1:T300)+SUM(Q1:V300)+SUM(Q1:BA300)+SUM(AG1:BL300)",
            ),
        ] {
            sheet.set_cell(a1(cell), formula_cell(formula));
        }
        for height in 1..=8 {
            for width in 1..=8 {
                let row = height * 8 + width;
                let at = CellRef::new(row, 1);
                let start = CellRef::new(row - height / 2, u32::from(width == 1));
                let end = CellRef::new(start.row + height - 1, start.col + width - 1);
                let r = row + 1;
                let formula = format!("A{r}+B{r}+D{r}+SUM(B{r}:C{r})+SUM(C{r}:D{r})");
                sheet.set_cell(at, formula_cell(&formula));
                sheet.set_array_formula(at, CellRange::new(start, end));
            }
        }
        for (at, range) in [
            ("B80", "A80:BL80"),
            ("B81", "A81:BR81"),
            ("Q82", "Q82:BR82"),
            ("A256", "A1:A300"),
            ("A257", "A1:XFD1048576"),
        ] {
            sheet.set_cell(a1(at), formula_cell("A16"));
            sheet.set_array_formula(a1(at), CellRange::parse_a1(range).unwrap());
        }
        wb.sheet_mut(SheetId(1)).unwrap().set_cell(
            a1("B1"),
            formula_cell("Sheet1!A16+Sheet1!A2:B2+Sheet1!BR81"),
        );
        let g = DepGraph::build(&wb);
        for sheet in [SheetId(0), SheetId(1)] {
            let mut index = g.reader_index(sheet);
            for row in 0..320 {
                for col in [0, 1, 2, 3, 16] {
                    let cell = CellRef::new(row, col);
                    let mut scanned: Vec<_> = g.dependents_of(sheet, cell).collect();
                    let mut indexed = Vec::new();
                    index.dependents_in_any_order(cell, false, &mut indexed);
                    scanned.sort_by_key(|(s, c)| (*s, c.row, c.col));
                    indexed.sort_by_key(|(s, c)| (*s, c.row, c.col));
                    assert_eq!(indexed, scanned, "{sheet:?} {}", cell.to_a1());
                }
            }
        }
    }

    #[test]
    fn reader_index_survives_value_edits_and_uses_current_spills() {
        let mut wb = wb2();
        let s = SheetId(0);
        wb.sheets[0].set_cell(a1("B1"), formula_cell("SEQUENCE(2)"));
        wb.sheets[0].set_cell(a1("C1"), formula_cell("B2"));
        wb.sheets[0].set_cell(a1("D1"), formula_cell("A1+1"));
        let mut graph = DepGraph::build(&wb);
        let mut found = Vec::new();
        graph.reader_index(s).dependents_of(a1("B1"), &mut found);
        assert!(found.is_empty());

        wb.sheets[0].set_calculated_value(a1("A1"), CellValue::Number { value: 3.0 });
        graph.set_formula(s, a1("A1"), None);
        crate::recalc_after(&mut wb, &mut graph, &[(s, a1("A1"))], None);
        assert!(graph.by_sheet[&s].index.get().is_some());

        wb.sheets[0].set_array_formula(a1("B1"), CellRange::new(a1("B1"), a1("B2")));
        graph.refresh_spills(&wb);
        assert!(graph.by_sheet[&s].index.get().is_some());
        graph.reader_index(s).dependents_of(a1("B1"), &mut found);
        assert_eq!(found, [(s, a1("C1"))]);

        wb.sheets[0].clear_array_formula(a1("B1"));
        graph.refresh_spills(&wb);
        found.clear();
        graph.reader_index(s).dependents_of(a1("B1"), &mut found);
        assert!(found.is_empty());
    }

    #[test]
    fn reader_index_yields_tall_readers_in_edge_order() {
        let mut wb = wb2();
        let sheet = wb.sheet_mut(SheetId(0)).unwrap();
        for (cell, formula) in [
            ("Z401", "SUM(1:300)"),
            ("Z402", "SUM(A1:A300)"),
            ("Z403", "SUM(A1:Q300)"),
            ("Z404", "SUM(1:300)"),
            ("Z405", "SUM(A1:A300)"),
            ("Z406", "SUM(A1:Q300)"),
        ] {
            sheet.set_cell(a1(cell), formula_cell(formula));
        }
        let g = DepGraph::build(&wb);
        let index = g.reader_index(SheetId(0));
        let col = a1("A1").col;
        let lookup = index.lookup.unwrap();
        assert_eq!(lookup.tall_columns[&col], [1, 4]);
        assert_eq!(lookup.tall_blocks[&(col / BLOCK_COLUMNS)], [2, 5]);
        assert_eq!(lookup.wide, [0, 3]);
        let mut indexed = Vec::new();
        index.dependents_of(a1("A1"), &mut indexed);
        let scanned: Vec<_> = g.dependents_of(SheetId(0), a1("A1")).collect();
        let expected: Vec<_> = (401..=406)
            .map(|row| (SheetId(0), a1(&format!("Z{row}"))))
            .collect();
        assert_eq!(scanned, expected);
        assert_eq!(indexed, expected);
    }

    #[test]
    fn rename_reresolves_references_and_reports_the_ones_that_moved() {
        let mut wb = wb2();
        let data = wb.sheet_mut(SheetId(1)).unwrap();
        data.set_cell(a1("A1"), formula_cell("Sheet1!A1+1"));
        data.set_cell(a1("B1"), formula_cell("Other!A1"));
        let mut g = DepGraph::build(&wb);
        assert_eq!(deps_a1(&g, "Sheet1", "A1", &wb), vec!["Data!A1"]);
        wb.sheets[0].name = "Other".into();
        wb.sheet_mut(SheetId(1))
            .unwrap()
            .set_cell(a1("A1"), formula_cell("Other!A1+1"));
        let rewritten = [(SheetId(1), a1("A1"))];
        assert_eq!(
            g.rename_sheets(&wb, &rewritten),
            vec![(SheetId(1), a1("B1"))]
        );
        assert_eq!(deps_a1(&g, "Other", "A1", &wb), vec!["Data!A1", "Data!B1"]);
    }

    #[test]
    fn rename_keeps_the_parsed_bodies_of_live_defined_names() {
        let mut wb = wb2();
        wb.defined_names.push(DefinedName {
            name: "Tick".into(),
            formula: "TODAY()".into(),
            local_sheet: None,
            hidden: false,
        });
        wb.sheet_mut(SheetId(0))
            .unwrap()
            .set_cell(a1("A1"), formula_cell("Tick"));
        let mut g = DepGraph::build(&wb);
        let body = Arc::downgrade(&g.asts.lock().unwrap()["TODAY()"]);
        wb.sheets[1].name = "Other".into();
        g.rename_sheets(&wb, &[]);
        let cached = g.asts.lock().unwrap().get("TODAY()").cloned();
        let body = body.upgrade().expect("the body's ast was dropped");
        assert!(cached.is_some_and(|cached| Arc::ptr_eq(&cached, &body)));
    }

    #[test]
    fn single_cell_dependents() {
        let mut wb = wb2();
        wb.sheet_mut(SheetId(0))
            .unwrap()
            .set_cell(a1("B1"), formula_cell("A1+1"));
        let g = DepGraph::build(&wb);
        assert_eq!(deps_a1(&g, "Sheet1", "A1", &wb), vec!["Sheet1!B1"]);
        assert!(deps_a1(&g, "Sheet1", "Z9", &wb).is_empty());
    }

    #[test]
    fn range_dependents_without_materializing_edges() {
        let mut wb = wb2();
        wb.sheet_mut(SheetId(0))
            .unwrap()
            .set_cell(a1("C1"), formula_cell("SUM(A1:A1000)"));
        let g = DepGraph::build(&wb);
        assert_eq!(deps_a1(&g, "Sheet1", "A5", &wb), vec!["Sheet1!C1"]);
        assert_eq!(deps_a1(&g, "Sheet1", "A1000", &wb), vec!["Sheet1!C1"]);
        assert!(deps_a1(&g, "Sheet1", "A1001", &wb).is_empty());
        assert_eq!(
            g.deps
                .get(&NodeKey::new(SheetId(0), a1("C1")))
                .unwrap()
                .edges
                .len(),
            1
        );
    }

    #[test]
    fn whole_column_dependencies_cover_future_rows() {
        let mut wb = wb2();
        wb.sheets[0].set_cell(a1("A1"), formula_cell("VLOOKUP(2,Data!$S:$V,4,FALSE)"));
        let graph = DepGraph::build(&wb);
        for cell in ["S1", "T999999", "V1048576"] {
            assert_eq!(deps_a1(&graph, "Data", cell, &wb), vec!["Sheet1!A1"]);
        }
        assert!(deps_a1(&graph, "Data", "W1", &wb).is_empty());
        assert!(deps_a1(&graph, "Sheet1", "S1", &wb).is_empty());
        assert_eq!(graph.by_sheet[&SheetId(1)].edges.len(), 1);
        assert_eq!(wb.sheets[1].iter_cells().count(), 0);
    }

    #[test]
    fn cross_sheet_edges_resolve_and_unknown_sheets_drop() {
        let mut wb = wb2();
        wb.sheet_mut(SheetId(1))
            .unwrap()
            .set_cell(a1("A1"), formula_cell("Sheet1!A1 + Ghost!B2"));
        let g = DepGraph::build(&wb);
        assert_eq!(deps_a1(&g, "Sheet1", "A1", &wb), vec!["Data!A1"]);
        assert_eq!(
            g.deps
                .get(&NodeKey::new(SheetId(1), a1("A1")))
                .unwrap()
                .edges
                .len(),
            1
        );
    }

    #[test]
    fn set_formula_swaps_edges() {
        let mut wb = wb2();
        wb.sheet_mut(SheetId(0))
            .unwrap()
            .set_cell(a1("C1"), formula_cell("A1"));
        let mut g = DepGraph::build(&wb);
        assert_eq!(deps_a1(&g, "Sheet1", "A1", &wb), vec!["Sheet1!C1"]);

        g.set_formula(SheetId(0), a1("C1"), Some("B1"));
        assert!(deps_a1(&g, "Sheet1", "A1", &wb).is_empty());
        assert_eq!(deps_a1(&g, "Sheet1", "B1", &wb), vec!["Sheet1!C1"]);

        g.set_formula(SheetId(0), a1("C1"), None);
        assert!(deps_a1(&g, "Sheet1", "B1", &wb).is_empty());
        assert!(!g.is_formula(SheetId(0), a1("C1")));
    }

    #[test]
    fn volatile_detection() {
        let mut wb = wb2();
        let s = wb.sheet_mut(SheetId(0)).unwrap();
        s.set_cell(a1("A1"), formula_cell("NOW()"));
        s.set_cell(a1("A2"), formula_cell("A1 + TODAY()"));
        s.set_cell(a1("A3"), formula_cell("A1 + 1"));
        let g = DepGraph::build(&wb);
        let mut vol: Vec<String> = g.volatile_cells().map(|(_, c)| c.to_a1()).collect();
        vol.sort();
        assert_eq!(vol, vec!["A1", "A2"]);
    }

    /// a join whose span the source can bound is an ordinary edge; one whose
    /// end moves with a value has to recompute every pass instead.
    #[test]
    fn range_join_is_an_edge_when_its_span_is_static() {
        let mut wb = wb2();
        let s = wb.sheet_mut(SheetId(0)).unwrap();
        s.set_cell(a1("E1"), formula_cell("SUM(A1:INDEX(A1:A9,3))"));
        s.set_cell(a1("E2"), formula_cell("SUM(B4:OFFSET(B4,0,C1))"));
        let g = DepGraph::build(&wb);
        assert_eq!(deps_a1(&g, "Sheet1", "A5", &wb), vec!["Sheet1!E1"]);
        let vol: Vec<String> = g.volatile_cells().map(|(_, c)| c.to_a1()).collect();
        assert_eq!(vol, vec!["E2"]);
    }

    #[test]
    fn static_offset_target_is_an_edge_and_not_volatile() {
        let mut wb = wb2();
        let s = wb.sheet_mut(SheetId(0)).unwrap();
        s.set_cell(a1("C1"), formula_cell("OFFSET($A$1, 0, 1)"));
        s.set_cell(a1("C2"), formula_cell("SUM(OFFSET(A1, 1, 0, 3, 1))"));
        let g = DepGraph::build(&wb);
        assert_eq!(deps_a1(&g, "Sheet1", "B1", &wb), vec!["Sheet1!C1"]);
        assert_eq!(deps_a1(&g, "Sheet1", "A3", &wb), vec!["Sheet1!C2"]);
        assert!(g.volatile_cells().next().is_none());
    }

    #[test]
    fn only_a_computed_offset_is_volatile() {
        let mut wb = wb2();
        let s = wb.sheet_mut(SheetId(0)).unwrap();
        s.set_cell(a1("C1"), formula_cell("OFFSET($A$1, B1, 0)"));
        s.set_cell(a1("C2"), formula_cell("OFFSET($A$1, 0, 1)"));
        s.set_cell(a1("C3"), formula_cell("OFFSET($A$1, -1, 0)"));
        let g = DepGraph::build(&wb);
        let vol: Vec<String> = g.volatile_cells().map(|(_, c)| c.to_a1()).collect();
        assert_eq!(vol, vec!["C1"]);
    }

    #[test]
    fn anchored_refs_normalize_to_same_node() {
        let mut wb = wb2();
        wb.sheet_mut(SheetId(0))
            .unwrap()
            .set_cell(a1("B1"), formula_cell("$A$1 + 1"));
        let g = DepGraph::build(&wb);
        assert_eq!(deps_a1(&g, "Sheet1", "A1", &wb), vec!["Sheet1!B1"]);
    }

    #[test]
    fn resolved_sheet_aliases_deduplicate() {
        let mut wb = wb2();
        wb.sheet_mut(SheetId(0))
            .unwrap()
            .set_cell(a1("C1"), formula_cell("A1+$A$1+sheet1!A1"));
        let graph = DepGraph::build(&wb);
        assert_eq!(
            graph
                .deps
                .get(&NodeKey::new(SheetId(0), a1("C1")))
                .unwrap()
                .edges
                .len(),
            1
        );
    }

    #[test]
    fn defined_name_edges_and_volatility_are_expanded() {
        let mut wb = wb2();
        wb.defined_names.extend([
            DefinedName {
                name: "Inputs".into(),
                formula: "Data!A1:A3".into(),
                local_sheet: None,
                hidden: false,
            },
            DefinedName {
                name: "Clock".into(),
                formula: "NOW()".into(),
                local_sheet: None,
                hidden: false,
            },
        ]);
        let sheet = wb.sheet_mut(SheetId(0)).unwrap();
        sheet.set_cell(a1("B1"), formula_cell("SUM(Inputs)"));
        sheet.set_cell(a1("B2"), formula_cell("Clock"));

        let graph = DepGraph::build(&wb);
        assert_eq!(deps_a1(&graph, "Data", "A2", &wb), vec!["Sheet1!B1"]);
        assert_eq!(
            graph.volatile_cells().collect::<Vec<_>>(),
            vec![(SheetId(0), a1("B2"))]
        );
    }

    #[test]
    fn deep_defined_name_chain_is_expanded_iteratively() {
        const NAME_COUNT: usize = 100_000;

        let mut wb = wb2();
        wb.defined_names.reserve(NAME_COUNT);
        for index in 0..NAME_COUNT {
            wb.defined_names.push(DefinedName {
                name: format!("Chain_{index}"),
                formula: if index + 1 == NAME_COUNT {
                    "Data!A1".into()
                } else {
                    format!("Chain_{}", index + 1)
                },
                local_sheet: None,
                hidden: false,
            });
        }
        wb.sheet_mut(SheetId(0))
            .unwrap()
            .set_cell(a1("B1"), formula_cell("Chain_0"));

        let graph = DepGraph::build(&wb);

        assert_eq!(deps_a1(&graph, "Data", "A1", &wb), vec!["Sheet1!B1"]);
        assert!(graph.volatile_cells().next().is_none());
    }

    #[test]
    fn defined_name_cycles_terminate() {
        let mut wb = wb2();
        wb.defined_names.extend([
            DefinedName {
                name: "First".into(),
                formula: "Second".into(),
                local_sheet: None,
                hidden: false,
            },
            DefinedName {
                name: "Second".into(),
                formula: "First".into(),
                local_sheet: None,
                hidden: false,
            },
        ]);
        wb.sheet_mut(SheetId(0))
            .unwrap()
            .set_cell(a1("B1"), formula_cell("First"));

        let graph = DepGraph::build(&wb);

        assert!(
            graph.deps[&NodeKey::new(SheetId(0), a1("B1"))]
                .edges
                .is_empty()
        );
        assert!(graph.volatile_cells().next().is_none());
    }

    #[test]
    fn spill_index_is_lazy_and_tracks_rectangle_changes() {
        let mut wb = wb2();
        let s = SheetId(0);
        let at = a1("A1");
        let cell = CellRange::new(a1("B2"), a1("B2"));
        let sheet = &mut wb.sheets[0];
        sheet.set_cell(at, formula_cell("SEQUENCE(2,2)"));
        sheet.set_array_formula(at, CellRange::new(at, cell.end));
        let mut graph = DepGraph::build(&wb);
        assert!(graph.spills_by_sheet[&s].index.get().is_none());
        assert_eq!(graph.spill_reads(s, cell).count(), 1);
        graph.refresh_spills(&wb);
        assert!(graph.spills_by_sheet[&s].index.get().is_some());

        wb.sheets[0].set_array_formula(at, CellRange::new(at, a1("B1")));
        graph.refresh_spills(&wb);
        assert_eq!(graph.spill_reads(s, cell).count(), 0);
        let first = CellRange::new(at, at);
        assert_eq!(graph.spill_reads(s, first).count(), 1);
        graph.set_formula(s, at, None);
        assert_eq!(graph.spill_reads(s, first).count(), 0);
    }
}
