//! sparse workbook containers and the calc-facing cell-access trait.

use std::borrow::Cow;
use std::collections::{BTreeMap, HashMap, btree_map};
use std::ops::{Range, RangeInclusive};

use serde::{Deserialize, Serialize};

use crate::addr::{CellRange, CellRef, ColId, RowId, SheetId};
use crate::chart::{ChartAnchor, SheetChart};
use crate::data_validation::DataValidationEdit;
use crate::date::DateSystem;
use crate::styles::Stylesheet;
use crate::value::CellValue;

#[cfg(feature = "test-counters")]
thread_local! {
    static USED_RANGE_SCANS: std::cell::Cell<u64> = const { std::cell::Cell::new(0) };
    static COL_STYLE_SCANS: std::cell::Cell<u64> = const { std::cell::Cell::new(0) };
}

#[cfg(feature = "test-counters")]
#[doc(hidden)]
pub fn used_range_scans() -> u64 {
    USED_RANGE_SCANS.get()
}

#[cfg(feature = "test-counters")]
#[doc(hidden)]
pub fn reset_used_range_scans() {
    USED_RANGE_SCANS.set(0);
}

#[cfg(feature = "test-counters")]
#[doc(hidden)]
pub fn col_style_scans() -> u64 {
    COL_STYLE_SCANS.get()
}

#[cfg(feature = "test-counters")]
#[doc(hidden)]
pub fn reset_col_style_scans() {
    COL_STYLE_SCANS.set(0);
}

/// upper bound on the cells one array formula may fill. a malformed or hostile
/// `ref` must not be able to ask for a sheet's worth of cells.
pub const MAX_SPILL_CELLS: usize = 262_144;

/// no longer enforced: a name table is bounded by [`MAX_DEFINED_NAME_BYTES`].
pub const MAX_DEFINED_NAMES: usize = 65_536;

/// upper bound on the memory one defined-name table holds, as counted by
/// [`defined_names_bytes`]. sized to the 32 MiB of text a parsed part may
/// retain, since every name and formula is text of `xl/workbook.xml`.
pub const MAX_DEFINED_NAME_BYTES: usize = 32 * 1024 * 1024;

/// what each entry costs on top of its text: about one `DefinedName` on a
/// 64-bit target, fixed so the bound reads the same on every target.
pub const DEFINED_NAME_ENTRY_BYTES: usize = 64;

/// the bytes a name table charges against [`MAX_DEFINED_NAME_BYTES`].
pub fn defined_names_bytes(names: &[DefinedName]) -> usize {
    names
        .iter()
        .fold(0, |total, name| total.saturating_add(name.retained_bytes()))
}

#[derive(Debug, Clone, Copy, PartialEq, Eq, Serialize, Deserialize)]
pub struct FreezePane {
    pub rows: RowId,
    pub cols: ColId,
    pub top_left: CellRef,
}

impl FreezePane {
    pub fn new(rows: RowId, cols: ColId, top_left: CellRef) -> Self {
        Self {
            rows,
            cols,
            top_left,
        }
    }
}

#[derive(Debug, Clone, PartialEq, Eq, Serialize, Deserialize)]
pub struct DefinedName {
    pub name: String,
    pub formula: String,
    pub local_sheet: Option<SheetId>,
    pub hidden: bool,
}

impl DefinedName {
    /// the bytes this entry charges against [`MAX_DEFINED_NAME_BYTES`].
    pub fn retained_bytes(&self) -> usize {
        DEFINED_NAME_ENTRY_BYTES
            .saturating_add(self.name.len())
            .saturating_add(self.formula.len())
    }
}

/// One `xl/tables/tableN.xml` definition: the rectangle a structured reference
/// resolves against, with the header and totals bands split out.
#[derive(Debug, Clone, PartialEq, Eq, Serialize, Deserialize)]
pub struct Table {
    pub name: String,
    pub sheet: SheetId,
    pub range: CellRange,
    pub header_rows: u32,
    pub totals_rows: u32,
    pub columns: Vec<String>,
    /// The style elements its `tableStyleInfo` turns on, lowest precedence first.
    #[serde(default, skip_serializing_if = "Vec::is_empty")]
    pub style: Vec<TableStyleElement>,
    /// Set for a table no source part defines, which a save writes in full.
    #[serde(default, skip_serializing_if = "Option::is_none")]
    pub created: Option<CreatedTable>,
    /// Whether a value is chosen in its own filter. Read from the table's part, so a table with
    /// `created` has none.
    #[serde(default, skip_serializing_if = "std::ops::Not::not")]
    pub filtered: bool,
}

/// What a created table's part holds beyond its [`Table`].
#[derive(Debug, Clone, PartialEq, Eq, Default, Serialize, Deserialize)]
pub struct CreatedTable {
    /// The built-in style it names.
    #[serde(default, skip_serializing_if = "Option::is_none")]
    pub style: Option<String>,
}

/// A `tableStyleElement` type a table draws, declared in precedence order.
#[derive(Debug, Clone, Copy, PartialEq, Eq, PartialOrd, Ord, Serialize, Deserialize)]
#[serde(rename_all = "camelCase")]
pub enum TableStyleElementType {
    WholeTable,
    FirstColumnStripe,
    SecondColumnStripe,
    FirstRowStripe,
    SecondRowStripe,
    LastColumn,
    FirstColumn,
    HeaderRow,
    TotalRow,
    FirstHeaderCell,
    LastHeaderCell,
    FirstTotalCell,
    LastTotalCell,
}

/// One resolved element of a table style; `size` is a stripe's band height or width.
#[derive(Debug, Clone, PartialEq, Eq, Serialize, Deserialize)]
pub struct TableStyleElement {
    pub kind: TableStyleElementType,
    pub size: u32,
    pub format: crate::styles::DifferentialFormat,
}

impl Table {
    /// Inclusive row band holding data, `None` when the table has no data rows.
    pub fn data_rows(&self) -> Option<(RowId, RowId)> {
        let top = self.range.start.row.checked_add(self.header_rows)?;
        let bottom = self.range.end.row.checked_sub(self.totals_rows)?;
        (top <= bottom).then_some((top, bottom))
    }

    /// Inclusive header band, `None` when the table has no header row.
    pub fn header_range(&self) -> Option<(RowId, RowId)> {
        if self.header_rows == 0 {
            return None;
        }
        let bottom = self.range.start.row.checked_add(self.header_rows - 1)?;
        Some((self.range.start.row, bottom.min(self.range.end.row)))
    }

    /// Inclusive totals band, `None` when the table has no totals row.
    pub fn totals_range(&self) -> Option<(RowId, RowId)> {
        if self.totals_rows == 0 {
            return None;
        }
        let top = self.range.end.row.checked_sub(self.totals_rows - 1)?;
        Some((top, self.range.end.row))
    }

    /// 0-based index of `column` within the table, matched case-insensitively.
    pub fn column_index(&self, column: &str) -> Option<u32> {
        let folded = column.to_lowercase();
        let ascii = column.is_ascii();
        let index = self.columns.iter().position(|name| {
            name.eq_ignore_ascii_case(column)
                || ((!ascii || !name.is_ascii()) && name.to_lowercase() == folded)
        })?;
        let index = u32::try_from(index).ok()?;
        let col = self.range.start.col.checked_add(index)?;
        (col <= self.range.end.col).then_some(index)
    }
}

#[derive(Debug, Clone, PartialEq, Eq, Serialize, Deserialize)]
#[serde(rename_all = "camelCase")]
pub struct ConditionalFormatRule {
    pub id: String,
    #[serde(rename = "type")]
    pub rule_type: String,
    #[serde(default, skip_serializing_if = "Option::is_none")]
    pub operator: Option<String>,
    #[serde(default)]
    pub formulas: Vec<String>,
    pub priority: u32,
    #[serde(default, skip_serializing_if = "Option::is_none")]
    pub dxf_id: Option<u32>,
    #[serde(default)]
    pub format: crate::styles::DifferentialFormat,
    #[serde(default, skip_serializing_if = "Option::is_none")]
    pub raw_xml: Option<String>,
}

impl ConditionalFormatRule {
    pub fn editable(&self) -> bool {
        matches!(self.rule_type.as_str(), "cellIs" | "expression")
    }
}

/// The elements of an `autoFilter` that choose values.
#[doc(hidden)]
pub const FILTER_CRITERIA: [&str; 6] = [
    "filters",
    "customFilters",
    "dynamicFilter",
    "top10",
    "colorFilter",
    "iconFilter",
];

#[derive(Debug, Clone, PartialEq, Eq, Serialize, Deserialize)]
pub struct AutoFilter {
    pub range: CellRange,
    pub raw_xml: Option<String>,
    pub source_count: u32,
    pub filter_columns: Vec<u32>,
    pub has_sort_state: bool,
}

#[derive(Debug, Clone, PartialEq, Eq, Default, Serialize, Deserialize)]
pub struct ConditionalFormatting {
    pub sqref: String,
    #[serde(default)]
    pub rules: Vec<ConditionalFormatRule>,
}

#[derive(Debug, Clone, PartialEq, Eq, Serialize, Deserialize)]
pub struct Hyperlink {
    pub range: CellRange,
    pub external_target: Option<String>,
    pub location: Option<String>,
    pub tooltip: Option<String>,
    pub display: Option<String>,
}

#[derive(Debug, Clone, PartialEq, Default)]
pub struct Cell {
    pub value: CellValue,
    /// original formula text without the leading `=`, if any.
    pub formula: Option<String>,
    /// index into the workbook style table (cellXfs).
    pub style: Option<u32>,
}

/// cells to relocate: each source address with the address it moves to, or
/// `None` when the cell is refused.
type CellMoves = Vec<((RowId, ColId), Option<(RowId, ColId)>)>;

/// `sheetFormatPr` sizing defaults. `custom_height` is the author's claim that
/// every unsized row is pinned at `default_row_height_pt`; without it an
/// unsized row takes the height of its tallest content.
#[derive(Debug, Clone, Copy, PartialEq, Default)]
pub struct SheetFormat {
    pub default_row_height_pt: Option<f64>,
    pub custom_height: bool,
    /// `zeroHeight`: rows without height, cells or row style are hidden.
    pub zero_height: bool,
    /// `defaultColWidth`: the stored width of a column no `<col>` sizes.
    pub default_col_width: Option<f64>,
    /// `baseColWidth`: digits a default column holds before padding, when
    /// `defaultColWidth` is absent.
    pub base_col_width: Option<u32>,
    /// `showGridLines="0"` on the first `sheetView`: the screen draws no gridlines.
    pub hide_gridlines: bool,
}

/// A column run's default style for missing cells.
#[derive(Debug, Clone, Copy, PartialEq, Eq, Serialize, Deserialize)]
pub struct ColStyle {
    pub first: ColId,
    pub last: ColId,
    pub xf: u32,
}

#[cfg(test)]
thread_local! {
    static CELL_STYLE_VISITS: std::cell::Cell<usize> = const { std::cell::Cell::new(0) };
}

#[derive(Debug, Clone, Default)]
struct CellStyles(std::sync::OnceLock<Vec<u32>>);

impl PartialEq for CellStyles {
    fn eq(&self, _other: &Self) -> bool {
        true
    }
}

#[doc(hidden)]
#[derive(Debug, Clone, PartialEq, Eq, Default)]
pub struct PictureEdits {
    pub added: Vec<AddedPicture>,
    pub changed: BTreeMap<String, ChangedPicture>,
}

impl PictureEdits {
    pub fn is_empty(&self) -> bool {
        self.added.is_empty() && self.changed.is_empty()
    }
}

/// Allocated by the first write, so a sheet without picture edits is copied at no cost.
#[doc(hidden)]
#[derive(Debug, Clone, Default)]
pub struct SheetPictures(Option<Box<PictureEdits>>);

impl SheetPictures {
    pub fn into_inner(self) -> PictureEdits {
        self.0.map_or_else(Default::default, |edits| *edits)
    }
}

impl std::ops::Deref for SheetPictures {
    type Target = PictureEdits;

    fn deref(&self) -> &PictureEdits {
        static EMPTY: PictureEdits = PictureEdits {
            added: Vec::new(),
            changed: BTreeMap::new(),
        };
        self.0.as_deref().unwrap_or(&EMPTY)
    }
}

impl std::ops::DerefMut for SheetPictures {
    fn deref_mut(&mut self) -> &mut PictureEdits {
        self.0.get_or_insert_default()
    }
}

impl PartialEq for SheetPictures {
    fn eq(&self, other: &Self) -> bool {
        **self == **other
    }
}

#[doc(hidden)]
#[derive(Debug, Clone, PartialEq, Eq)]
pub struct AddedPicture {
    pub id: String,
    pub media: String,
    pub anchor: ChartAnchor,
    pub alt_text: Option<String>,
}

#[doc(hidden)]
#[derive(Debug, Clone, PartialEq, Eq)]
pub struct ChangedPicture {
    pub media: String,
    pub anchor: ChartAnchor,
    pub removed: bool,
}

#[derive(Debug, Clone, PartialEq, Default)]
pub struct Sheet {
    pub name: String,
    cells: BTreeMap<(RowId, ColId), Cell>,
    cell_styles: CellStyles,
    pub freeze_pane: Option<FreezePane>,
    pub hyperlinks: Vec<Hyperlink>,
    pub conditional_formats: Vec<ConditionalFormatting>,
    /// Edits over the validations the file holds, which stay in its worksheet
    /// part; oldest first.
    pub data_validation_edits: Vec<DataValidationEdit>,
    pub auto_filter: Option<AutoFilter>,
    pub merges: Vec<CellRange>,
    pub col_widths: BTreeMap<ColId, f64>,
    pub row_heights: BTreeMap<RowId, f64>,
    pub hidden_col_widths: BTreeMap<ColId, f64>,
    pub hidden_row_heights: BTreeMap<RowId, f64>,
    /// heights the save gives rows without one that auto-fit taller than the
    /// default, written as `ht` without `customHeight`; empty outside a save.
    pub fitted_row_heights: BTreeMap<RowId, f64>,
    /// parsed from `sheetFormatPr` and the first `sheetView`; read by the
    /// renderer, never by the writer.
    pub format: SheetFormat,
    /// Column defaults in source order.
    pub col_styles: Vec<ColStyle>,
    pub row_styles: BTreeMap<RowId, u32>,
    pub charts: Vec<SheetChart>,
    #[doc(hidden)]
    pub pictures: SheetPictures,
    /// anchors of `t="array"` formulas mapped to the rectangle their result
    /// occupies. authored from the file, then kept current by recalc.
    array_formulas: BTreeMap<(RowId, ColId), CellRange>,
}

/// every sheet row may carry its own style, as a column-wide fill or border
/// formatted down to the last row does.
pub const MAX_ROW_STYLES: usize = crate::addr::MAX_ROWS as usize;

/// [`Sheet::effective_style`] for many cells of one sheet, scanning the column
/// runs once per column.
pub struct ColumnDefaults<'a> {
    sheet: &'a Sheet,
    cols: HashMap<ColId, Option<u32>>,
}

/// Column defaults as ascending, disjoint runs, built one source run at a time;
/// later runs win.
#[derive(Debug, Clone, Default)]
pub struct ColumnRuns {
    runs: BTreeMap<ColId, ColStyle>,
}

impl ColumnRuns {
    pub fn push(&mut self, run: ColStyle) {
        crate::open_timing! {
            let _timing = crate::open_timing::span("style_column_runs");
            crate::open_timing::count("style_column_runs_input", 1);
        }
        if run.first > run.last {
            return;
        }
        let runs = &mut self.runs;
        let after = run.last.saturating_add(1);
        let before = runs.range(..run.first).next_back().map(|(_, &prior)| prior);
        if let Some(before) = before
            && before.last >= run.first
        {
            runs.insert(
                before.first,
                ColStyle {
                    last: run.first - 1,
                    ..before
                },
            );
            if before.last > run.last {
                runs.insert(
                    after,
                    ColStyle {
                        first: after,
                        ..before
                    },
                );
            }
        }
        let inside = runs
            .range(run.first..=run.last)
            .map(|(&first, _)| first)
            .collect::<Vec<_>>();
        for first in inside {
            crate::open_timing! {
                crate::open_timing::count("style_column_runs_visited", 1);
            }
            let Some(old) = runs.remove(&first) else {
                continue;
            };
            if old.last > run.last {
                runs.insert(
                    after,
                    ColStyle {
                        first: after,
                        ..old
                    },
                );
            }
        }
        runs.insert(run.first, run);
    }

    pub fn style(&self, col: ColId) -> Option<u32> {
        self.runs
            .range(..=col)
            .next_back()
            .filter(|(_, run)| run.last >= col)
            .map(|(_, run)| run.xf)
    }

    fn into_runs(self) -> Vec<ColStyle> {
        let mut out: Vec<ColStyle> = Vec::with_capacity(self.runs.len());
        for run in self.runs.into_values() {
            match out.last_mut() {
                Some(last) if last.xf == run.xf && last.last.saturating_add(1) == run.first => {
                    last.last = run.last;
                }
                _ => out.push(run),
            }
        }
        out
    }
}

impl<'a> ColumnDefaults<'a> {
    pub fn new(sheet: &'a Sheet) -> Self {
        Self {
            sheet,
            cols: HashMap::new(),
        }
    }

    pub fn effective_style(&mut self, at: CellRef) -> Option<u32> {
        let sheet = self.sheet;
        sheet.effective_style_with(at, |col| self.col_style(col))
    }

    pub fn inherited_style(&mut self, at: CellRef) -> Option<u32> {
        let sheet = self.sheet;
        sheet.inherited_style_with(at, |col| self.col_style(col))
    }

    fn col_style(&mut self, col: ColId) -> Option<u32> {
        let sheet = self.sheet;
        if sheet.col_styles.is_empty() {
            return None;
        }
        *self.cols.entry(col).or_insert_with(|| sheet.col_style(col))
    }
}

impl Sheet {
    pub fn new(name: impl Into<String>) -> Self {
        Self {
            name: name.into(),
            ..Self::default()
        }
    }

    /// the rectangle the array formula anchored at `at` currently fills.
    pub fn array_formula(&self, at: CellRef) -> Option<CellRange> {
        self.array_formulas.get(&(at.row, at.col)).copied()
    }

    pub fn set_array_formula(&mut self, at: CellRef, spill: CellRange) {
        self.array_formulas.insert((at.row, at.col), spill);
    }

    pub fn clear_array_formula(&mut self, at: CellRef) {
        self.array_formulas.remove(&(at.row, at.col));
    }

    /// every array-formula anchor with its rectangle, in address order.
    pub fn array_formulas(&self) -> impl Iterator<Item = (CellRef, CellRange)> + '_ {
        self.array_formulas
            .iter()
            .map(|(&(row, col), &spill)| (CellRef::new(row, col), spill))
    }

    #[doc(hidden)]
    pub fn array_formulas_after(
        &self,
        after: Option<(RowId, ColId)>,
    ) -> impl Iterator<Item = (CellRef, CellRange)> + '_ {
        use std::ops::Bound::{Excluded, Unbounded};

        self.array_formulas
            .range((after.map_or(Unbounded, Excluded), Unbounded))
            .map(|(&(row, col), &spill)| (CellRef::new(row, col), spill))
    }

    pub fn cell(&self, at: CellRef) -> Option<&Cell> {
        self.cells.get(&(at.row, at.col))
    }

    /// Column default; later runs win.
    pub fn col_style(&self, col: ColId) -> Option<u32> {
        #[cfg(feature = "test-counters")]
        COL_STYLE_SCANS.set(COL_STYLE_SCANS.get().wrapping_add(1));
        self.col_styles
            .iter()
            .rev()
            .find(|run| {
                crate::open_timing! {
                    crate::open_timing::count("style_column_scan_runs", 1);
                }
                (run.first..=run.last).contains(&col)
            })
            .map(|run| run.xf)
    }

    /// Column defaults as ascending, disjoint runs; later runs win.
    pub fn col_style_runs(&self) -> Vec<ColStyle> {
        let mut runs = ColumnRuns::default();
        for &run in &self.col_styles {
            runs.push(run);
        }
        runs.into_runs()
    }

    /// The default a missing cell takes: its row's, then its column's.
    pub fn inherited_style(&self, at: CellRef) -> Option<u32> {
        self.inherited_style_with(at, |col| self.col_style(col))
    }

    /// [`Sheet::inherited_style`] with the column defaults `columns` holds.
    pub fn inherited_style_in(&self, at: CellRef, columns: &ColumnRuns) -> Option<u32> {
        self.inherited_style_with(at, |col| columns.style(col))
    }

    /// Existing cells use their own xf; missing cells inherit.
    pub fn effective_style(&self, at: CellRef) -> Option<u32> {
        self.effective_style_with(at, |col| self.col_style(col))
    }

    fn inherited_style_with(
        &self,
        at: CellRef,
        col_style: impl FnOnce(ColId) -> Option<u32>,
    ) -> Option<u32> {
        crate::open_timing! {
            let _timing = crate::open_timing::span("style_inherited");
            crate::open_timing::count("style_inherited_rows", 1);
        }
        match self.row_styles.get(&at.row) {
            Some(&style) => Some(style),
            None => {
                crate::open_timing! {
                    crate::open_timing::count("style_inherited_cols", 1);
                }
                col_style(at.col)
            }
        }
    }

    fn effective_style_with(
        &self,
        at: CellRef,
        col_style: impl FnOnce(ColId) -> Option<u32>,
    ) -> Option<u32> {
        crate::open_timing! {
            let _timing = crate::open_timing::span("style_effective");
            crate::open_timing::count("style_effective_cells", 1);
        }
        match self.cell(at) {
            Some(cell) => cell.style,
            None => self.inherited_style_with(at, col_style),
        }
    }

    pub fn cell_mut(&mut self, at: CellRef) -> Option<&mut Cell> {
        self.cell_styles.0.take();
        self.cells.get_mut(&(at.row, at.col))
    }

    #[doc(hidden)]
    pub fn adopt_cells(&mut self, mut cells: BTreeMap<(RowId, ColId), Cell>) {
        cells.retain(|_, cell| *cell != Cell::default());
        self.cell_styles.0.take();
        self.cells = cells;
    }

    #[doc(hidden)]
    pub fn used_cell_styles(&self) -> &[u32] {
        self.cell_styles.0.get_or_init(|| {
            // at most one pass over authored cells between mutable cell accesses
            #[cfg(test)]
            CELL_STYLE_VISITS.set(CELL_STYLE_VISITS.get() + self.cells.len());
            let styles: std::collections::BTreeSet<u32> =
                self.cells.values().filter_map(|cell| cell.style).collect();
            styles.into_iter().collect()
        })
    }

    /// writes a computed value, keeping the cell's formula and style; returns
    /// the value it replaced.
    #[doc(hidden)]
    pub fn set_calculated_value(&mut self, at: CellRef, value: CellValue) -> CellValue {
        if let Some(cell) = self.cells.get_mut(&(at.row, at.col)) {
            let replaced = std::mem::replace(&mut cell.value, value);
            if *cell == Cell::default() {
                self.cells.remove(&(at.row, at.col));
            }
            replaced
        } else {
            self.set_cell(
                at,
                Cell {
                    value,
                    ..Cell::default()
                },
            );
            CellValue::Empty
        }
    }

    pub fn set_cell(&mut self, at: CellRef, cell: Cell) {
        if self.cell(at).and_then(|cell| cell.style) != cell.style {
            self.cell_styles.0.take();
        }
        if cell == Cell::default() {
            self.cells.remove(&(at.row, at.col));
        } else {
            self.cells.insert((at.row, at.col), cell);
        }
    }

    /// moves every occupied cell to the address `remap` names; the cells it
    /// refuses come back in address order. cells already at their target are
    /// left untouched, and a target several cells reach keeps the one from the
    /// largest source address.
    pub fn remap_cells(
        &mut self,
        remap: impl Fn(CellRef) -> Option<CellRef>,
    ) -> Vec<(CellRef, Cell)> {
        self.cell_styles.0.take();
        self.remap_array_formulas(&remap);
        let mut dropped = Vec::new();
        self.cells.retain(|_, cell| *cell != Cell::default());
        let mut plan: CellMoves = Vec::new();
        let mut split: Option<(RowId, ColId)> = None;
        let mut suffix = true;
        for &at in self.cells.keys() {
            let target = match remap(CellRef::new(at.0, at.1)) {
                Some(to) if (to.row, to.col) != at => Some((to.row, to.col)),
                Some(_) => {
                    if split.is_some() {
                        suffix = false;
                    }
                    continue;
                }
                None => None,
            };
            if split.is_none() {
                split = Some(at);
            }
            plan.push((at, target));
        }
        let Some(split) = split else {
            return dropped;
        };
        if suffix && plan.iter().all(|(_, to)| to.is_none_or(|to| to >= split)) {
            let mut rebuilt = BTreeMap::new();
            let mut tail = self.cells.split_off(&split).into_iter();
            for ((row, col), target) in plan {
                let (_, cell) = tail.next().expect("plan covers every split-off cell");
                match target {
                    Some(to) => {
                        rebuilt.insert(to, cell);
                    }
                    None => dropped.push((CellRef::new(row, col), cell)),
                }
            }
            self.cells.append(&mut rebuilt);
        } else {
            let old = std::mem::take(&mut self.cells);
            for ((row, col), cell) in old {
                let Some(to) = remap(CellRef::new(row, col)) else {
                    dropped.push((CellRef::new(row, col), cell));
                    continue;
                };
                self.cells.insert((to.row, to.col), cell);
            }
        }
        dropped
    }

    /// move each array anchor with its cell, translating its rectangle by the
    /// same delta; anchors the remap refuses lose their array identity.
    fn remap_array_formulas(&mut self, remap: &impl Fn(CellRef) -> Option<CellRef>) {
        if self.array_formulas.is_empty() {
            return;
        }
        let mut moved = BTreeMap::new();
        for (&(row, col), &spill) in &self.array_formulas {
            let Some(to) = remap(CellRef::new(row, col)) else {
                continue;
            };
            let rows = spill.end.row.saturating_sub(spill.start.row);
            let cols = spill.end.col.saturating_sub(spill.start.col);
            let end = CellRef::new(
                to.row.saturating_add(rows).min(crate::addr::MAX_ROWS - 1),
                to.col.saturating_add(cols).min(crate::addr::MAX_COLS - 1),
            );
            moved.insert((to.row, to.col), CellRange::new(to, end));
        }
        self.array_formulas = moved;
    }

    /// ordered iteration over occupied cells (row-major).
    pub fn iter_cells(&self) -> impl Iterator<Item = (CellRef, &Cell)> {
        self.cells
            .iter()
            .map(|(&(row, col), cell)| (CellRef::new(row, col), cell))
    }

    pub fn iter_cells_in_rect(
        &self,
        rows: Range<RowId>,
        cols: Range<ColId>,
    ) -> impl Iterator<Item = (CellRef, &Cell)> {
        let start_col = cols.start;
        let end_col = cols.end.max(start_col);
        rows.flat_map(move |row| {
            self.cells
                .range((row, start_col)..(row, end_col))
                .map(|(&(row, col), cell)| (CellRef::new(row, col), cell))
        })
    }

    /// stored cells inside `range`, row-major, without enumerating its empty
    /// positions: each step seeks the next stored cell.
    pub fn cells_in_range(&self, range: CellRange) -> SparseCells<'_> {
        SparseCells {
            cells: &self.cells,
            range,
            next: Some((range.start.row, range.start.col)),
            seeks: 0,
            ahead: None,
            steps: WALK_STEPS,
            lookups: 0,
        }
    }

    /// Whether `row` has no visible extent.
    pub fn row_hidden(&self, row: RowId) -> bool {
        match self.row_heights.get(&row) {
            Some(&height) => no_extent(height),
            None => {
                self.format.zero_height
                    && !self.row_styles.contains_key(&row)
                    && self
                        .cells
                        .range((row, 0)..=(row, ColId::MAX))
                        .next()
                        .is_none()
            }
        }
    }

    /// whether `col` has no width: hidden or authored at zero.
    pub fn col_hidden(&self, col: ColId) -> bool {
        self.col_widths
            .get(&col)
            .is_some_and(|&width| no_extent(width))
    }

    /// maximal runs of rows inside `rows` that [`Sheet::row_hidden`] hides, as
    /// inclusive pairs in order; skips empty rows in bulk.
    pub fn hidden_row_spans(
        &self,
        rows: RangeInclusive<RowId>,
    ) -> impl Iterator<Item = (RowId, RowId)> + '_ {
        let mut heights = self.row_heights.range(rows.clone()).peekable();
        let mut styles = self
            .row_styles
            .range(rows.clone())
            .take(if self.format.zero_height {
                usize::MAX
            } else {
                0
            })
            .peekable();
        let (first, last) = (*rows.start(), *rows.end());
        let mut next = (self.format.zero_height && first <= last).then_some(first);
        let mut cells = std::iter::from_fn(move || {
            let start = next?;
            let (&(row, _), _) = self.cells.range((start, 0)..=(last, ColId::MAX)).next()?;
            next = row.checked_add(1).filter(|&row| row <= last);
            Some(row)
        })
        .peekable();
        let entries = std::iter::from_fn(move || {
            let height_row = heights.peek().map(|entry| *entry.0);
            let style_row = styles.peek().map(|entry| *entry.0);
            let cell_row = cells.peek().copied();
            let row = [height_row, style_row, cell_row]
                .into_iter()
                .flatten()
                .min()?;
            let hidden = if height_row == Some(row) {
                no_extent(*heights.next()?.1)
            } else {
                false
            };
            if style_row == Some(row) {
                styles.next();
            }
            if cell_row == Some(row) {
                cells.next();
            }
            Some((row, hidden))
        });
        HiddenSpans::new(entries, rows, self.format.zero_height)
    }

    /// maximal runs of columns inside `cols` that [`Sheet::col_hidden`] hides.
    pub fn hidden_col_spans(
        &self,
        cols: RangeInclusive<ColId>,
    ) -> impl Iterator<Item = (ColId, ColId)> + '_ {
        HiddenSpans::new(
            self.col_widths
                .range(cols.clone())
                .map(|(&col, &width)| (col, no_extent(width))),
            cols,
            false,
        )
    }

    pub fn hyperlink_at(&self, at: CellRef) -> Option<&Hyperlink> {
        self.hyperlinks.iter().find(|link| link.range.contains(at))
    }

    /// the last row [`Sheet::used_range`] covers.
    fn last_used_row(&self) -> Option<RowId> {
        let cells = self
            .cells
            .first_key_value()
            .zip(self.cells.last_key_value())
            .map(|((&(first, _), _), (&(last, _), _))| (first, last));
        let ranges = self
            .hyperlinks
            .iter()
            .map(|link| link.range)
            .chain(self.merges.iter().copied())
            .map(|range| (range.start.row, range.end.row));
        let (top, bottom) = cells
            .into_iter()
            .chain(ranges)
            .reduce(|(top, bottom), (start, end)| (top.min(start), bottom.max(end)))?;
        Some(top.max(bottom))
    }

    pub fn used_range(&self) -> Option<CellRange> {
        #[cfg(feature = "test-counters")]
        USED_RANGE_SCANS.set(USED_RANGE_SCANS.get().wrapping_add(1));
        let mut bounds = self
            .cells
            .keys()
            .map(|&(row, col)| CellRange::new(CellRef::new(row, col), CellRef::new(row, col)))
            .chain(self.hyperlinks.iter().map(|link| link.range))
            .chain(self.merges.iter().copied());
        let first = bounds.next()?;
        let (mut min_r, mut max_r, mut min_c, mut max_c) = (
            first.start.row,
            first.end.row,
            first.start.col,
            first.end.col,
        );
        for range in bounds {
            let r = range.start.row;
            let c = range.start.col;
            min_r = min_r.min(r);
            max_r = max_r.max(range.end.row);
            min_c = min_c.min(c);
            max_c = max_c.max(range.end.col);
        }
        Some(CellRange::new(
            CellRef::new(min_r, min_c),
            CellRef::new(max_r, max_c),
        ))
    }
}

fn no_extent(extent: f64) -> bool {
    extent <= 0.0
}

/// runs of hidden indices from the sized entries of one axis; an index without
/// an entry is hidden when `unsized_hidden`.
struct HiddenSpans<I> {
    sized: I,
    next: Option<u32>,
    last: u32,
    unsized_hidden: bool,
    run: Option<(u32, u32)>,
}

impl<I: Iterator<Item = (u32, bool)>> HiddenSpans<I> {
    fn new(sized: I, span: RangeInclusive<u32>, unsized_hidden: bool) -> Self {
        let (first, last) = span.into_inner();
        Self {
            sized,
            next: (first <= last).then_some(first),
            last,
            unsized_hidden,
            run: None,
        }
    }

    /// classifies `start..=end`, returning the run a visible index closes.
    fn mark(&mut self, start: u32, end: u32, hidden: bool) -> Option<(u32, u32)> {
        if start > end {
            return None;
        }
        if hidden {
            self.run = Some((self.run.map_or(start, |(first, _)| first), end));
            None
        } else {
            self.run.take()
        }
    }
}

impl<I: Iterator<Item = (u32, bool)>> Iterator for HiddenSpans<I> {
    type Item = (u32, u32);

    fn next(&mut self) -> Option<Self::Item> {
        loop {
            let Some(next) = self.next else {
                return self.run.take();
            };
            let closed = match self.sized.next() {
                Some((index, hidden)) => {
                    let gap = match index.checked_sub(1) {
                        Some(before) if index > next => {
                            self.mark(next, before, self.unsized_hidden)
                        }
                        _ => None,
                    };
                    self.next = index.checked_add(1).filter(|&after| after <= self.last);
                    gap.or(self.mark(index, index, hidden))
                }
                None => {
                    self.next = None;
                    self.mark(next, self.last, self.unsized_hidden)
                }
            };
            if closed.is_some() {
                return closed;
            }
        }
    }
}

type StoredCell<'a> = (&'a (RowId, ColId), &'a Cell);

/// stored cells a cursor passes before it looks the next one up in the map.
const WALK_STEPS: u8 = 16;
/// lookups after which a cursor that no longer walks tries it again.
const LOOKUPS_UNTIL_WALK: u8 = 64;

/// where a cursor's last search began, the cell it found and the cells after it.
struct Ahead<'a> {
    began: (RowId, ColId),
    found: Option<StoredCell<'a>>,
    rest: btree_map::Range<'a, (RowId, ColId), Cell>,
}

/// cursor over the stored cells of one rectangle; see [`Sheet::cells_in_range`].
pub struct SparseCells<'a> {
    cells: &'a BTreeMap<(RowId, ColId), Cell>,
    range: CellRange,
    next: Option<(RowId, ColId)>,
    seeks: u64,
    ahead: Option<Ahead<'a>>,
    /// steps to walk before a lookup: fewer after each walk that fell short.
    steps: u8,
    /// lookups made since it stopped walking.
    lookups: u8,
}

impl<'a> SparseCells<'a> {
    /// the first stored cell at or after `from`, past the range or in it.
    fn first_from(&mut self, from: (RowId, ColId)) -> Option<StoredCell<'a>> {
        if self.steps > 0
            && let Some(ahead) = &mut self.ahead
            && ahead.began <= from
        {
            ahead.began = from;
            for _ in 0..=self.steps {
                match ahead.found {
                    Some((at, _)) if *at < from => ahead.found = ahead.rest.next(),
                    found => {
                        self.steps = WALK_STEPS;
                        return found;
                    }
                }
            }
            self.steps /= 2;
            self.lookups = 0;
        } else if self.steps == 0 {
            self.lookups += 1;
            if self.lookups == LOOKUPS_UNTIL_WALK {
                self.steps = WALK_STEPS;
            }
        }
        let mut rest = self.cells.range(from..);
        let found = rest.next();
        self.ahead = Some(Ahead {
            began: from,
            found,
            rest,
        });
        found
    }

    /// searches made so far; rows whose stored cells all sit outside the
    /// column band cost one each.
    pub fn seeks(&self) -> u64 {
        self.seeks
    }

    /// continue from the first column of the row after `row`.
    pub fn skip_row(&mut self, row: RowId) {
        self.next = (row < self.range.end.row).then(|| (row + 1, self.range.start.col));
    }
}

impl<'a> Iterator for SparseCells<'a> {
    type Item = (CellRef, &'a Cell);

    fn next(&mut self) -> Option<Self::Item> {
        let end = (self.range.end.row, self.range.end.col);
        loop {
            let from = self.next.filter(|from| *from <= end)?;
            self.seeks += 1;
            let Some((&(row, col), cell)) = self.first_from(from).filter(|(at, _)| **at <= end)
            else {
                self.next = None;
                return None;
            };
            if col < self.range.start.col {
                self.next = Some((row, self.range.start.col));
            } else if col > self.range.end.col {
                self.skip_row(row);
            } else {
                self.next = if col < self.range.end.col {
                    Some((row, col + 1))
                } else {
                    (row < self.range.end.row).then(|| (row + 1, self.range.start.col))
                };
                return Some((CellRef::new(row, col), cell));
            }
        }
    }
}

#[derive(Debug, Clone, PartialEq)]
pub struct Workbook {
    pub full_precision: bool,
    pub iterate: bool,
    pub sheets: Vec<Sheet>,
    pub date_system: DateSystem,
    pub defined_names: Vec<DefinedName>,
    /// shared string table as parsed; kept for round-trip fidelity.
    pub shared_strings: Vec<String>,
    /// parsed style tables + theme; a cell's `style` indexes `styles.cell_xfs`.
    pub styles: Stylesheet,
    /// table parts, in package order; structured references resolve through them.
    pub tables: Vec<Table>,
    #[doc(hidden)]
    pub picture_media: BTreeMap<String, std::sync::Arc<[u8]>>,
}

impl Default for Workbook {
    fn default() -> Self {
        Self {
            full_precision: true,
            iterate: false,
            sheets: Vec::new(),
            date_system: DateSystem::default(),
            defined_names: Vec::new(),
            shared_strings: Vec::new(),
            styles: Stylesheet::default(),
            tables: Vec::new(),
            picture_media: BTreeMap::new(),
        }
    }
}

impl Workbook {
    pub fn sheet(&self, id: SheetId) -> Option<&Sheet> {
        self.sheets.get(id.0 as usize)
    }

    pub fn sheet_mut(&mut self, id: SheetId) -> Option<&mut Sheet> {
        self.sheets.get_mut(id.0 as usize)
    }

    pub fn sheet_by_name(&self, name: &str) -> Option<(SheetId, &Sheet)> {
        let name = name.to_lowercase();
        self.sheets
            .iter()
            .enumerate()
            .find(|(_, sheet)| sheet.name.to_lowercase() == name)
            .map(|(i, s)| (SheetId(i as u32), s))
    }

    pub fn table(&self, name: &str) -> Option<&Table> {
        self.tables
            .iter()
            .find(|table| table.name.eq_ignore_ascii_case(name))
    }

    /// the name `sheet` sees under `name`, its own first. `[0]!name` is the
    /// workbook's.
    pub fn defined_name(&self, sheet: SheetId, name: &str) -> Option<&DefinedName> {
        let (local, name) = match name.strip_prefix("[0]!") {
            Some(name) => (None, name),
            None => (Some(sheet), name),
        };
        self.defined_names
            .iter()
            .find(|defined| defined.local_sheet == local && defined.name.eq_ignore_ascii_case(name))
            .or_else(|| {
                self.defined_names.iter().find(|defined| {
                    defined.local_sheet.is_none() && defined.name.eq_ignore_ascii_case(name)
                })
            })
    }
}

/// read access the calc engine evaluates through.
pub trait CellProvider {
    fn workbook(&self) -> Option<&Workbook> {
        None
    }

    fn value(&self, sheet: SheetId, at: CellRef) -> CellValue;
    /// Borrowing variant of `value`; absent cells read as `CellValue::Empty`.
    fn value_cow(&self, sheet: SheetId, at: CellRef) -> Cow<'_, CellValue> {
        Cow::Owned(self.value(sheet, at))
    }
    fn formula(&self, sheet: SheetId, at: CellRef) -> Option<&str>;
    fn sheet_id(&self, name: &str) -> Option<SheetId>;
    fn defined_name(&self, _sheet: SheetId, _name: &str) -> Option<&DefinedName> {
        None
    }

    /// the table a structured reference names, matched case-insensitively.
    fn table(&self, _name: &str) -> Option<&Table> {
        None
    }

    /// rows worth materializing for a whole-column reference; `0` means the
    /// sheet is empty. bounds array evaluation to authored data.
    fn used_rows(&self, _sheet: SheetId) -> RowId {
        0
    }

    /// columns worth materializing for a whole-row reference; `0` means the
    /// sheet is empty. bounds array evaluation to authored data.
    fn used_cols(&self, _sheet: SheetId) -> ColId {
        0
    }

    /// the rectangle the array formula anchored at `at` fills, if any.
    fn spill_range(&self, _sheet: SheetId, _at: CellRef) -> Option<CellRange> {
        None
    }
}

impl CellProvider for Workbook {
    fn workbook(&self) -> Option<&Workbook> {
        Some(self)
    }

    fn value(&self, sheet: SheetId, at: CellRef) -> CellValue {
        self.value_cow(sheet, at).into_owned()
    }

    fn value_cow(&self, sheet: SheetId, at: CellRef) -> Cow<'_, CellValue> {
        match self.sheet(sheet).and_then(|s| s.cell(at)) {
            Some(cell) => Cow::Borrowed(&cell.value),
            None => Cow::Owned(CellValue::Empty),
        }
    }

    fn formula(&self, sheet: SheetId, at: CellRef) -> Option<&str> {
        self.sheet(sheet)?.cell(at)?.formula.as_deref()
    }

    fn sheet_id(&self, name: &str) -> Option<SheetId> {
        self.sheet_by_name(name).map(|(id, _)| id)
    }

    fn defined_name(&self, sheet: SheetId, name: &str) -> Option<&DefinedName> {
        self.defined_name(sheet, name)
    }

    fn table(&self, name: &str) -> Option<&Table> {
        self.table(name)
    }

    fn used_rows(&self, sheet: SheetId) -> RowId {
        self.sheet(sheet)
            .and_then(Sheet::last_used_row)
            .map_or(0, |row| row.saturating_add(1))
    }

    fn used_cols(&self, sheet: SheetId) -> ColId {
        self.sheet(sheet)
            .and_then(Sheet::used_range)
            .map_or(0, |range| range.end.col.saturating_add(1))
    }

    fn spill_range(&self, sheet: SheetId, at: CellRef) -> Option<CellRange> {
        self.sheet(sheet)?.array_formula(at)
    }
}

#[cfg(test)]
mod tests {
    use super::*;

    #[test]
    fn used_cell_styles_are_cached_until_cells_can_change() {
        let mut sheet = Sheet::new("Sheet1");
        sheet.set_cell(
            CellRef::new(0, 0),
            Cell {
                style: Some(1),
                ..Cell::default()
            },
        );
        CELL_STYLE_VISITS.set(0);
        assert_eq!(sheet.used_cell_styles(), &[1]);
        assert_eq!(sheet.used_cell_styles(), &[1]);
        assert_eq!(CELL_STYLE_VISITS.get(), 1);
        sheet.set_calculated_value(CellRef::new(0, 0), CellValue::Number { value: 12.0 });
        assert_eq!(sheet.used_cell_styles(), &[1]);
        assert_eq!(CELL_STYLE_VISITS.get(), 1);
        sheet.cell_mut(CellRef::new(0, 0)).unwrap().style = Some(2);
        assert_eq!(sheet.used_cell_styles(), &[2]);
        assert_eq!(CELL_STYLE_VISITS.get(), 2);
        sheet.adopt_cells(BTreeMap::new());
        assert!(sheet.used_cell_styles().is_empty());
    }

    #[test]
    fn bulk_cell_adoption_matches_set_cell() {
        let cells = BTreeMap::from([
            ((0, 0), Cell::default()),
            (
                (0, 1),
                Cell {
                    style: Some(0),
                    ..Cell::default()
                },
            ),
            (
                (0, 2),
                Cell {
                    style: Some(7),
                    ..Cell::default()
                },
            ),
            (
                (1, 0),
                Cell {
                    formula: Some(String::new()),
                    ..Cell::default()
                },
            ),
            (
                (1, 1),
                Cell {
                    value: CellValue::Text {
                        value: String::new(),
                    },
                    ..Cell::default()
                },
            ),
            (
                (1, 2),
                Cell {
                    value: CellValue::Number { value: 0.0 },
                    ..Cell::default()
                },
            ),
            (
                (2, 0),
                Cell {
                    value: CellValue::Bool { value: false },
                    ..Cell::default()
                },
            ),
            (
                (2, 1),
                Cell {
                    value: CellValue::Number { value: 2.0 },
                    formula: Some("1+1".into()),
                    style: Some(1),
                },
            ),
            (
                (u32::MAX, u32::MAX),
                Cell {
                    style: Some(2),
                    ..Cell::default()
                },
            ),
        ]);
        for cells in [cells, BTreeMap::new()] {
            let mut actual = Sheet::new("Data");
            actual.set_cell(
                CellRef::new(9, 9),
                Cell {
                    style: Some(1),
                    ..Cell::default()
                },
            );
            actual.set_array_formula(
                CellRef::new(1, 1),
                CellRange::new(CellRef::new(1, 1), CellRef::new(2, 1)),
            );
            actual.col_widths.insert(3, 12.0);
            actual.row_heights.insert(4, 20.0);
            let mut expected = actual.clone();
            expected.cells.clear();
            for (&(row, col), cell) in &cells {
                expected.set_cell(CellRef::new(row, col), cell.clone());
            }
            actual.adopt_cells(cells);
            assert_eq!(actual, expected);
        }
    }

    #[test]
    fn sparse_set_get_and_used_range() {
        let mut sheet = Sheet::new("Sheet1");
        assert!(sheet.used_range().is_none());

        let b2 = CellRef::parse_a1("B2").unwrap();
        let d7 = CellRef::parse_a1("D7").unwrap();
        sheet.set_cell(
            b2,
            Cell {
                value: CellValue::Number { value: 1.0 },
                ..Cell::default()
            },
        );
        sheet.set_cell(
            d7,
            Cell {
                value: CellValue::Text { value: "x".into() },
                ..Cell::default()
            },
        );

        assert_eq!(sheet.used_range().unwrap().to_a1(), "B2:D7");
        assert_eq!(sheet.iter_cells().count(), 2);

        sheet.set_cell(b2, Cell::default());
        assert_eq!(sheet.used_range().unwrap().to_a1(), "D7");
    }

    #[test]
    fn cells_in_range_seeks_only_stored_rows() {
        let mut sheet = Sheet::new("Sheet1");
        for a1 in ["A1", "C1", "B2", "D2", "C1000000", "B1048576"] {
            sheet.set_cell(
                CellRef::parse_a1(a1).unwrap(),
                Cell {
                    value: CellValue::Number { value: 1.0 },
                    ..Cell::default()
                },
            );
        }
        let range = CellRange::parse_a1("B1:C1048576").unwrap();
        let mut cells = sheet.cells_in_range(range);
        let found = cells.by_ref().map(|(at, _)| at.to_a1()).collect::<Vec<_>>();
        assert_eq!(found, ["C1", "B2", "C1000000", "B1048576"]);
        assert!(cells.seeks() <= 8, "{} seeks", cells.seeks());

        let mut skipping = sheet.cells_in_range(range);
        assert_eq!(skipping.next().unwrap().0.to_a1(), "C1");
        skipping.skip_row(1);
        assert_eq!(skipping.next().unwrap().0.to_a1(), "C1000000");
        assert_eq!(
            sheet
                .cells_in_range(CellRange::parse_a1("E1:F9").unwrap())
                .count(),
            0
        );
    }

    /// what [`SparseCells`] finds when it looks every cell up in the map.
    fn looked_up(
        sheet: &Sheet,
        range: CellRange,
        skip: impl Fn(CellRef) -> Option<RowId>,
    ) -> (Vec<CellRef>, u64) {
        let (mut found, mut seeks) = (Vec::new(), 0);
        let end = (range.end.row, range.end.col);
        let mut next = Some((range.start.row, range.start.col));
        while let Some(from) = next.filter(|from| *from <= end) {
            seeks += 1;
            let Some((&(row, col), _)) = sheet.cells.range(from..=end).next() else {
                break;
            };
            let after = |row| (row < range.end.row).then(|| (row + 1, range.start.col));
            next = if col < range.start.col {
                Some((row, range.start.col))
            } else if col > range.end.col {
                after(row)
            } else {
                let at = CellRef::new(row, col);
                found.push(at);
                match skip(at) {
                    Some(row) => after(row),
                    None if col < range.end.col => Some((row, col + 1)),
                    None => after(row),
                }
            };
        }
        (found, seeks)
    }

    #[test]
    fn walking_to_the_next_cell_finds_what_a_lookup_finds() {
        let mut seed = 0x2026_1231u32;
        let mut below = |limit: u32| {
            seed = seed.wrapping_mul(1_664_525).wrapping_add(1_013_904_223);
            (seed >> 8) % limit
        };
        for _ in 0..300 {
            let mut sheet = Sheet::new("Sheet1");
            let (rows, cols) = (1 + below(40), 1 + below(60));
            for _ in 0..below(rows * cols + 1) {
                let at = CellRef::new(below(rows), below(cols));
                let value = CellValue::Number { value: 1.0 };
                sheet.set_cell(
                    at,
                    Cell {
                        value,
                        ..Cell::default()
                    },
                );
            }
            let start = CellRef::new(below(rows), below(cols));
            let end = CellRef::new(start.row + below(rows), start.col + below(cols));
            let range = CellRange::new(start, end);
            let skipped = below(7);
            for skip in [
                &|_: CellRef| None as Option<RowId>,
                &|at: CellRef| (at.col % 7 == skipped).then_some(at.row),
                &|at: CellRef| (at.col % 5 == skipped).then_some(at.row + 2),
            ] as [&dyn Fn(CellRef) -> Option<RowId>; 3]
            {
                let mut cells = sheet.cells_in_range(range);
                let mut found = Vec::new();
                while let Some((at, _)) = cells.next() {
                    found.push(at);
                    if let Some(row) = skip(at) {
                        cells.skip_row(row);
                    }
                }
                assert_eq!((found, cells.seeks()), looked_up(&sheet, range, skip));
            }
        }
    }

    #[test]
    fn a_cursor_sent_back_finds_the_earlier_cells_again() {
        let mut sheet = Sheet::new("Sheet1");
        for row in 0..4 {
            let value = CellValue::Number { value: 1.0 };
            sheet.set_cell(
                CellRef::new(row, 1),
                Cell {
                    value,
                    ..Cell::default()
                },
            );
        }
        let mut cells = sheet.cells_in_range(CellRange::parse_a1("A1:C4").unwrap());
        let mut at = || cells.next().unwrap().0.row;
        assert_eq!([at(), at(), at()], [0, 1, 2]);
        cells.skip_row(0);
        assert_eq!(cells.map(|(at, _)| at.row).collect::<Vec<_>>(), [1, 2, 3]);
    }

    #[test]
    fn hidden_spans_agree_with_the_per_index_predicates() {
        let mut sheet = Sheet::new("Sheet1");
        for (row, height) in [
            (2, 0.0),
            (3, 0.0),
            (5, 12.0),
            (6, 0.0),
            (9, 15.0),
            (12, 0.0),
        ] {
            sheet.row_heights.insert(row, height);
        }
        for (col, width) in [(0, 0.0), (1, 8.0), (2, 0.0), (3, 0.0), (7, 0.0)] {
            sheet.col_widths.insert(col, width);
        }
        for row in [0, 3, 4] {
            for col in [0, 3] {
                sheet.set_cell(
                    CellRef::new(row, col),
                    Cell {
                        style: Some(0),
                        ..Cell::default()
                    },
                );
            }
        }
        sheet.row_styles.extend([(7, 0), (9, 0)]);
        let brute = |hidden: &dyn Fn(u32) -> bool, first: u32, last: u32| {
            let mut spans: Vec<(u32, u32)> = Vec::new();
            for index in first..=last {
                if !hidden(index) {
                    continue;
                }
                match spans.last_mut() {
                    Some(span) if span.1 + 1 == index => span.1 = index,
                    _ => spans.push((index, index)),
                }
            }
            spans
        };
        for zero_height in [false, true] {
            sheet.format.zero_height = zero_height;
            for (first, last) in [(0, 14), (3, 9), (5, 5), (10, 11), (6, 6)] {
                assert_eq!(
                    sheet.hidden_row_spans(first..=last).collect::<Vec<_>>(),
                    brute(&|row| sheet.row_hidden(row), first, last),
                    "rows {first}..={last} zero_height={zero_height}"
                );
            }
        }
        for (first, last) in [(0, 9), (2, 3), (4, 6)] {
            assert_eq!(
                sheet.hidden_col_spans(first..=last).collect::<Vec<_>>(),
                brute(&|col| sheet.col_hidden(col), first, last)
            );
        }
        sheet.format.zero_height = true;
        assert_eq!(
            sheet.hidden_row_spans(0..=crate::addr::MAX_ROWS - 1).last(),
            Some((10, crate::addr::MAX_ROWS - 1))
        );
    }

    #[test]
    fn zero_height_hidden_spans_skip_long_empty_ranges() {
        let mut sheet = Sheet::new("Rows");
        sheet.format.zero_height = true;
        sheet.row_styles.insert(0, 0);
        sheet.row_heights.insert(500_000, 0.0);
        let last = crate::addr::MAX_ROWS - 1;
        sheet.set_cell(
            CellRef::new(last, 0),
            Cell {
                style: Some(0),
                ..Cell::default()
            },
        );
        assert_eq!(
            sheet.hidden_row_spans(0..=last).collect::<Vec<_>>(),
            [(1, last - 1)]
        );
        sheet.set_cell(CellRef::new(last, 0), Cell::default());
        assert_eq!(
            sheet.hidden_row_spans(0..=last).collect::<Vec<_>>(),
            [(1, last)]
        );
        sheet.row_styles.clear();
        assert_eq!(
            sheet.hidden_row_spans(0..=last).collect::<Vec<_>>(),
            [(0, last)]
        );
    }

    #[test]
    fn hidden_rows_and_columns_have_no_extent() {
        let mut sheet = Sheet::new("Sheet1");
        sheet.row_heights.insert(1, 0.0);
        sheet.row_heights.insert(2, 15.0);
        sheet.col_widths.insert(3, 0.0);
        assert!(sheet.row_hidden(1));
        assert!(!sheet.row_hidden(2) && !sheet.row_hidden(3));
        assert!(sheet.col_hidden(3) && !sheet.col_hidden(4));
        sheet.format.zero_height = true;
        assert!(sheet.row_hidden(3) && !sheet.row_hidden(2));
    }

    #[test]
    fn workbook_cell_provider() {
        let mut wb = Workbook::default();
        wb.sheets.push(Sheet::new("Data"));
        wb.defined_names.push(DefinedName {
            name: "Answer".into(),
            formula: "A1".into(),
            local_sheet: None,
            hidden: false,
        });
        let a1 = CellRef::parse_a1("A1").unwrap();
        wb.sheet_mut(SheetId(0)).unwrap().set_cell(
            a1,
            Cell {
                value: CellValue::Number { value: 42.0 },
                formula: Some("40+2".into()),
                style: None,
            },
        );

        let id = wb.sheet_id("Data").unwrap();
        assert_eq!(wb.sheet_id("data"), Some(id));
        assert_eq!(wb.value(id, a1), CellValue::Number { value: 42.0 });
        assert_eq!(wb.formula(id, a1), Some("40+2"));
        assert_eq!(
            wb.value(id, CellRef::parse_a1("Z9").unwrap()),
            CellValue::Empty
        );
        assert!(wb.sheet_id("Nope").is_none());
        assert_eq!(
            CellProvider::defined_name(&wb, id, "answer").map(|defined| defined.formula.as_str()),
            Some("A1")
        );
    }

    #[test]
    fn local_defined_name_shadows_workbook_name() {
        let mut wb = Workbook::default();
        wb.sheets.push(Sheet::new("Data"));
        wb.defined_names.extend([
            DefinedName {
                name: "Rate".into(),
                formula: "1".into(),
                local_sheet: None,
                hidden: false,
            },
            DefinedName {
                name: "rate".into(),
                formula: "2".into(),
                local_sheet: Some(SheetId(0)),
                hidden: false,
            },
        ]);

        assert_eq!(
            wb.defined_name(SheetId(0), "RATE")
                .map(|defined| defined.formula.as_str()),
            Some("2")
        );
        assert_eq!(
            wb.defined_name(SheetId(1), "RATE")
                .map(|defined| defined.formula.as_str()),
            Some("1")
        );
        assert_eq!(
            wb.defined_name(SheetId(0), "[0]!RATE")
                .map(|defined| defined.formula.as_str()),
            Some("1")
        );
    }

    #[test]
    fn iterates_only_cells_in_rectangle() {
        let mut sheet = Sheet::new("Data");
        for address in ["A1", "B2", "C3", "Z100"] {
            sheet.set_cell(
                CellRef::parse_a1(address).unwrap(),
                Cell {
                    value: CellValue::Number { value: 1.0 },
                    ..Cell::default()
                },
            );
        }
        let cells: Vec<_> = sheet
            .iter_cells_in_rect(0..3, 0..2)
            .map(|(cell, _)| cell.to_a1())
            .collect();
        assert_eq!(cells, vec!["A1", "B2"]);
        let mut reversed = 1..2;
        std::mem::swap(&mut reversed.start, &mut reversed.end);
        assert_eq!(sheet.iter_cells_in_rect(0..3, reversed).count(), 0);
    }

    #[test]
    fn hyperlinks_are_addressable_and_extend_the_used_range() {
        let mut sheet = Sheet::new("Data");
        sheet.hyperlinks.push(Hyperlink {
            range: CellRange::parse_a1("C4:D5").unwrap(),
            external_target: Some("https://example.com".into()),
            location: None,
            tooltip: None,
            display: Some("Example".into()),
        });

        assert_eq!(sheet.used_range().unwrap().to_a1(), "C4:D5");
        assert_eq!(
            sheet
                .hyperlink_at(CellRef::parse_a1("D5").unwrap())
                .and_then(|link| link.display.as_deref()),
            Some("Example")
        );
        assert!(
            sheet
                .hyperlink_at(CellRef::parse_a1("A1").unwrap())
                .is_none()
        );
    }

    #[test]
    fn used_rows_ends_where_the_used_range_ends() {
        fn check(sheet: &Sheet) {
            let want = sheet.used_range().map_or(0, |range| range.end.row + 1);
            let mut workbook = Workbook::default();
            workbook.sheets.push(sheet.clone());
            assert_eq!(workbook.used_rows(SheetId(0)), want, "{sheet:?}");
        }
        let number = |value: f64| Cell {
            value: CellValue::Number { value },
            ..Cell::default()
        };
        let mut sheet = Sheet::new("Data");
        check(&sheet);
        for a1 in ["C3", "A1", "Z2", "B9", "A9", "XFD1"] {
            sheet.set_cell(CellRef::parse_a1(a1).unwrap(), number(1.0));
            check(&sheet);
        }
        sheet.set_cell(CellRef::parse_a1("B1048576").unwrap(), number(2.0));
        check(&sheet);
        for a1 in ["B1048576", "A9", "B9"] {
            sheet.set_cell(CellRef::parse_a1(a1).unwrap(), Cell::default());
            check(&sheet);
        }
        sheet.merges.push(CellRange::parse_a1("D4:E40").unwrap());
        check(&sheet);
        sheet.hyperlinks.push(Hyperlink {
            range: CellRange::parse_a1("F50:F60").unwrap(),
            external_target: None,
            location: Some("Data!A1".into()),
            tooltip: None,
            display: None,
        });
        check(&sheet);
        sheet.merges.push(CellRange::parse_a1("A100:B120").unwrap());
        check(&sheet);
        let mut links_only = Sheet::new("Links");
        links_only.hyperlinks = sheet.hyperlinks.clone();
        check(&links_only);
        let mut merges_only = Sheet::new("Merges");
        merges_only.merges = sheet.merges.clone();
        check(&merges_only);
        assert_eq!(Workbook::default().used_rows(SheetId(3)), 0);
    }

    /// the used-row count as a full scan of the used range computes it.
    fn scanned_used_rows(workbook: &Workbook, sheet: SheetId) -> RowId {
        workbook
            .sheet(sheet)
            .and_then(Sheet::used_range)
            .map_or(0, |range| range.end.row.saturating_add(1))
    }

    const FEATURES: [&str; 12] = [
        "data",
        "style-only cell",
        "cleared cell",
        "merge below",
        "hyperlink below",
        "row properties",
        "conditional format below",
        "spill extent",
        "table below",
        "reversed hyperlink",
        "reversed merge",
        "cell emptied in place",
    ];

    /// a range stored with its start below its end.
    fn reversed(start: (RowId, ColId), end: (RowId, ColId)) -> CellRange {
        CellRange {
            start: CellRef::new(start.0, start.1),
            end: CellRef::new(end.0, end.1),
        }
    }

    /// a sheet with the features whose bits are set in `mask`, each placed
    /// below the data, and the used-row count the scan gives.
    fn featured(mask: u32) -> (Workbook, RowId) {
        let at = |a1: &str| CellRef::parse_a1(a1).unwrap();
        let mut sheet = Sheet::new("Data");
        let mut workbook = Workbook::default();
        let mut bounds: Vec<(RowId, RowId)> = Vec::new();
        let has = |bit: u32| mask & (1 << bit) != 0;
        if has(0) {
            for a1 in ["A1", "C10", "B4"] {
                sheet.set_cell(
                    at(a1),
                    Cell {
                        value: CellValue::Number { value: 1.0 },
                        ..Cell::default()
                    },
                );
            }
            bounds.push((0, 9));
        }
        if has(1) {
            sheet.set_cell(
                at("B30"),
                Cell {
                    style: Some(1),
                    ..Cell::default()
                },
            );
            bounds.push((29, 29));
        }
        if has(2) {
            sheet.set_cell(
                at("D50"),
                Cell {
                    value: CellValue::Text { value: "x".into() },
                    ..Cell::default()
                },
            );
            sheet.set_cell(at("D50"), Cell::default());
        }
        if has(3) {
            sheet.merges.push(CellRange::parse_a1("E40:F60").unwrap());
            bounds.push((39, 59));
        }
        if has(4) {
            sheet.hyperlinks.push(Hyperlink {
                range: CellRange::parse_a1("G70").unwrap(),
                external_target: Some("https://example.com".into()),
                location: None,
                tooltip: None,
                display: None,
            });
            bounds.push((69, 69));
        }
        if has(5) {
            sheet.row_heights.insert(79, 30.0);
            sheet.hidden_row_heights.insert(80, 15.0);
            sheet.row_styles.insert(81, 1);
        }
        if has(6) {
            sheet.conditional_formats.push(ConditionalFormatting {
                sqref: "A90:C100".into(),
                rules: Vec::new(),
            });
        }
        if has(7) {
            sheet.set_array_formula(at("H1"), CellRange::parse_a1("H1:H120").unwrap());
        }
        if has(8) {
            workbook.tables.push(Table {
                name: "Table1".into(),
                sheet: SheetId(0),
                range: CellRange::parse_a1("A130:C140").unwrap(),
                header_rows: 1,
                totals_rows: 0,
                columns: vec!["a".into(), "b".into(), "c".into()],
                style: Vec::new(),
                filtered: false,
                created: None,
            });
        }
        if has(9) {
            sheet.hyperlinks.push(Hyperlink {
                range: reversed((149, 7), (0, 7)),
                external_target: None,
                location: Some("Data!A1".into()),
                tooltip: None,
                display: None,
            });
            bounds.push((149, 0));
        }
        if has(10) {
            sheet.merges.push(reversed((159, 8), (2, 9)));
            bounds.push((159, 2));
        }
        if has(11) {
            sheet.set_cell(
                at("I200"),
                Cell {
                    value: CellValue::Number { value: 3.0 },
                    ..Cell::default()
                },
            );
            *sheet.cell_mut(at("I200")).unwrap() = Cell::default();
            bounds.push((199, 199));
        }
        workbook.sheets.push(sheet);
        let expected = bounds
            .into_iter()
            .reduce(|(top, bottom), (start, end)| (top.min(start), bottom.max(end)))
            .map_or(0, |(top, bottom)| top.max(bottom) + 1);
        (workbook, expected)
    }

    #[test]
    fn reversed_links_and_merges_count_as_the_scan_counts_them() {
        let link = |range: CellRange| Hyperlink {
            range,
            external_target: None,
            location: Some("Data!A1".into()),
            tooltip: None,
            display: None,
        };
        let cell = Cell {
            value: CellValue::Number { value: 1.0 },
            ..Cell::default()
        };
        let mut links_only = Sheet::new("Data");
        links_only.hyperlinks.push(link(reversed((99, 0), (0, 0))));
        let mut merges_only = Sheet::new("Data");
        merges_only.merges.push(reversed((99, 0), (0, 1)));
        let mut both = Sheet::new("Data");
        both.set_cell(CellRef::new(4, 0), cell.clone());
        both.set_cell(CellRef::new(7, 2), cell);
        both.hyperlinks.push(link(reversed((99, 3), (0, 3))));
        both.merges.push(reversed((120, 4), (1, 5)));
        for (sheet, want) in [(links_only, 100), (merges_only, 100), (both, 8)] {
            let mut workbook = Workbook::default();
            workbook.sheets.push(sheet);
            assert_eq!(scanned_used_rows(&workbook, SheetId(0)), want);
            assert_eq!(workbook.used_rows(SheetId(0)), want);
        }
    }

    #[test]
    fn a_cell_emptied_through_cell_mut_still_counts_as_the_scan_counts_it() {
        let mut sheet = Sheet::new("Data");
        sheet.set_cell(
            CellRef::new(2, 0),
            Cell {
                value: CellValue::Number { value: 1.0 },
                ..Cell::default()
            },
        );
        sheet.set_cell(
            CellRef::new(40, 1),
            Cell {
                value: CellValue::Text { value: "x".into() },
                ..Cell::default()
            },
        );
        *sheet.cell_mut(CellRef::new(40, 1)).unwrap() = Cell::default();
        let mut workbook = Workbook::default();
        workbook.sheets.push(sheet);
        assert_eq!(scanned_used_rows(&workbook, SheetId(0)), 41);
        assert_eq!(workbook.used_rows(SheetId(0)), 41);
    }

    #[test]
    fn used_rows_matches_the_used_range_scan_on_generated_sheets() {
        for mask in 0..1u32 << FEATURES.len() {
            let (workbook, expected) = featured(mask);
            let names: Vec<&str> = (0..FEATURES.len())
                .filter(|bit| mask & (1 << bit) != 0)
                .map(|bit| FEATURES[bit])
                .collect();
            let scanned = scanned_used_rows(&workbook, SheetId(0));
            assert_eq!(workbook.used_rows(SheetId(0)), scanned, "{names:?}");
            assert_eq!(scanned, expected, "{names:?}");
        }
    }
}
