//! tree-walking evaluator; reads cells only through `xlsx_model::CellProvider`.
//! coercion follows excel; errors propagate leftmost-first.

use hashbrown::{HashMap, HashSet};
use std::borrow::Cow;
use std::cell::{Cell, RefCell};
use std::ops::RangeInclusive;
use std::rc::Rc;
use std::sync::atomic::{AtomicU64, Ordering};
use std::sync::{Arc, Mutex};

use xlsx_model::sheet_qualifier::is_path_qualifier;
use xlsx_model::{CellProvider, CellRef, CellValue, DateSystem, ErrorValue, SheetId};

use crate::TableSpec;
use crate::array::{Binding, evaluate_array};
use crate::deps::{mentions_workbook_index, names_other_workbook, reads_other_workbook};
use crate::fmath;
use crate::functions::Func;
use crate::functions::criteria_index::CriteriaCache;
use crate::functions::math::fifteen;
use crate::graph::{DepGraph, formula_source};
use crate::lexer::{SheetSpan, TokKind, lex_for_evaluation};
use crate::locale::FormulaLocale;
use crate::parser::{BinaryOp, Expr, UnaryOp, parse_released_definition, parse_with_sheet_span};
use crate::reference::table_rect;

pub const MAX_EVALUATION_CELL_VISITS: u64 = 1_100_000;
pub const MAX_RECALCULATION_CELL_VISITS: u64 = 10_000_000;
/// bytes of text one formula may create or copy, and one recalculation.
pub const MAX_EVALUATION_TEXT_BYTES: u64 = 64 << 20;
pub const MAX_RECALCULATION_TEXT_BYTES: u64 = 512 << 20;
pub const MAX_CELL_TEXT_CHARS: usize = 32_767;
const MAX_DEFINED_NAME_DEPTH: usize = 256;
/// names one formula may have bound at once across nested `LET`/`LAMBDA`.
const MAX_BINDINGS: usize = 1024;
/// nested `LAMBDA` invocations, so a callback chain cannot exhaust the stack.
/// the parser's depth cap already keeps real formulas well under this.
const MAX_LAMBDA_DEPTH: usize = 64;

#[cfg(test)]
thread_local! {
    static DEFINED_NAME_EXPANSIONS: Cell<usize> = const { Cell::new(0) };
    static DEFINED_NAME_PARSES: Cell<usize> = const { Cell::new(0) };
    static LAMBDA_CALLS: Cell<usize> = const { Cell::new(0) };
}

pub(crate) struct EvaluationBudget {
    remaining: Cell<u64>,
    text: Cell<u64>,
    refused: Cell<bool>,
    pub(crate) currency_coercion: crate::coercion::CurrencyCoercion,
    settling: Cell<bool>,
    spill_round_pending: Cell<bool>,
    pub(crate) pending_formulas: RefCell<HashSet<(SheetId, CellRef)>>,
    #[cfg(test)]
    pub(crate) criteria_index_enabled: Cell<bool>,
    /// cells criteria indexes read, kept or rolled back
    #[cfg(test)]
    pub(crate) criteria_index_reads: Cell<u64>,
    criteria_cache: Rc<RefCell<CriteriaCache>>,
    hidden_rows: RefCell<HashMap<SheetId, (RangeInclusive<u32>, RowSpans)>>,
    filtered: RefCell<HashMap<SheetId, bool>>,
}

/// rows as inclusive spans in order.
type RowSpans = Rc<Vec<(u32, u32)>>;

impl EvaluationBudget {
    pub(crate) fn set_settling(&self, settling: bool) {
        self.settling.set(settling);
    }

    /// start a spill round: indexes built from the previous round's values
    /// are dropped.
    pub(crate) fn begin_spill_round(&self) {
        self.criteria_cache.borrow_mut().clear();
        self.hidden_rows.borrow_mut().clear();
        self.spill_round_pending.set(false);
    }

    pub(crate) fn schedule_spill_round(&self) {
        if !self.spill_round_pending.replace(true) {
            self.criteria_cache.borrow_mut().clear();
        }
    }

    /// whether a criteria index built in this pass covers `at`
    #[cfg(test)]
    pub(crate) fn criteria_index_covers(&self, sheet: SheetId, at: CellRef) -> bool {
        self.criteria_cache.borrow().covers(sheet, at)
    }

    pub(crate) fn invalidate_criteria_cell(&self, sheet: SheetId, at: CellRef) {
        self.criteria_cache.borrow_mut().invalidate(sheet, at);
    }

    pub(crate) fn new(limit: u64) -> Self {
        Self::with_text(limit, MAX_RECALCULATION_TEXT_BYTES)
    }

    pub(crate) fn with_text(cells: u64, bytes: u64) -> Self {
        Self {
            remaining: Cell::new(cells),
            text: Cell::new(bytes),
            refused: Cell::new(false),
            currency_coercion: crate::coercion::CurrencyCoercion::default(),
            settling: Cell::new(false),
            spill_round_pending: Cell::new(false),
            pending_formulas: RefCell::new(HashSet::new()),
            #[cfg(test)]
            criteria_index_enabled: Cell::new(true),
            #[cfg(test)]
            criteria_index_reads: Cell::new(0),
            criteria_cache: Rc::new(RefCell::new(CriteriaCache::default())),
            hidden_rows: RefCell::default(),
            filtered: RefCell::default(),
        }
    }

    /// a budget taking up where one that [`EvaluationBudget::left`] read
    /// stopped.
    pub(crate) fn resumed(cells: u64, text: u64, refused: bool) -> Self {
        let budget = Self::with_text(cells, text);
        budget.refused.set(refused);
        budget
    }

    /// the cell visits and text bytes left, and whether work was turned away.
    pub(crate) fn left(&self) -> (u64, u64, bool) {
        (self.remaining.get(), self.text.get(), self.refused.get())
    }

    pub(crate) fn consume(&self, count: u64) -> bool {
        self.granted(take(&self.remaining, count))
    }

    fn consume_text(&self, bytes: u64) -> bool {
        self.granted(take(&self.text, bytes))
    }

    fn granted(&self, granted: bool) -> bool {
        if !granted {
            self.refused.set(true);
        }
        granted
    }

    /// whether this budget has turned any work away.
    pub(crate) fn refused(&self) -> bool {
        self.refused.get()
    }

    fn can_consume(&self, count: u64) -> bool {
        count <= self.remaining.get()
    }

    fn can_consume_text(&self, bytes: u64) -> bool {
        bytes <= self.text.get()
    }

    #[cfg(test)]
    pub(crate) fn remaining(&self) -> u64 {
        self.remaining.get()
    }
}

/// an open array evaluation; see [`EvalContext::array_scope`].
pub(crate) struct ArrayScope<'c>(&'c Cell<u32>);

impl Drop for ArrayScope<'_> {
    fn drop(&mut self) {
        self.0.set(self.0.get() - 1);
    }
}

/// take `count` from what is left, or nothing when that is not enough.
fn take(left: &Cell<u64>, count: u64) -> bool {
    let remaining = left.get();
    if count > remaining {
        return false;
    }
    left.set(remaining - count);
    true
}

/// evaluation environment: the cell source, the sheet unqualified refs resolve
/// against, and the cell the formula belongs to.
pub struct EvalContext<'a> {
    pub provider: &'a dyn CellProvider,
    pub sheet: SheetId,
    /// the cell this formula belongs to; `None` -> referenceless ROW()/COLUMN()
    /// return #VALUE!.
    pub cell: Option<CellRef>,
    /// wall-clock as an excel date serial; `None` -> TODAY()/NOW() return #VALUE!.
    pub now_serial: Option<f64>,
    /// seed for the volatile random functions; `None` takes a fresh stream from
    /// a process-local counter. set before the first draw; later writes are
    /// ignored because the stream has already started.
    pub rand_seed: Option<u64>,
    pub date_system: DateSystem,
    random_state: Rc<Cell<Option<u64>>>,
    remaining_cell_visits: Rc<Cell<u64>>,
    remaining_text_bytes: Rc<Cell<u64>>,
    exhausted: Rc<Cell<bool>>,
    unhandled_budget_errors: Rc<Cell<u64>>,
    unsupported_functions: Rc<Cell<u64>>,
    /// names of the uncomputable and unknown functions this evaluation
    /// called, in call order; no handler answers for them.
    uncomputable: Rc<RefCell<Vec<String>>>,
    other_workbook: Rc<Cell<bool>>,
    defined_name_stack: Rc<RefCell<Vec<DefinedNameKey>>>,
    defined_name_values: Rc<RefCell<DefinedNameValues>>,
    array_depth: Rc<Cell<u32>>,
    bindings: Rc<RefCell<Vec<Binding>>>,
    lambda_depth: Rc<Cell<usize>>,
    shared_budget: Option<Rc<EvaluationBudget>>,
    currency_coercion: crate::coercion::CurrencyCoercion,
    pub(crate) criteria_cache: Rc<RefCell<CriteriaCache>>,
    pub(crate) spill_index: Option<&'a DepGraph>,
    /// recalc-wide parse memo; `None` for one-off `evaluate` calls.
    pub(crate) parse_cache: Option<&'a ParseCache>,
    /// defined-name ASTs shared by derived contexts when `parse_cache` is `None`.
    parsed_definitions: Rc<RefCell<ParsedDefinitions>>,
    /// a graph whose names match the provider's, looked up instead of
    /// scanning them; `None` reads names through the provider.
    pub(crate) name_index: Option<&'a DepGraph>,
    /// the cells an uncomputable call keeps unevaluated, consulted on every
    /// read of a formula whose reads the graph cannot know ahead.
    pub(crate) held_cells: Option<&'a dyn HeldCells>,
}

/// what a read tells a formula about the cell it reads.
pub(crate) trait HeldCells {
    /// the uncomputable functions keeping the cell at `at` unevaluated, if
    /// any do.
    fn held(&self, sheet: SheetId, at: CellRef) -> Option<Vec<String>>;
}

impl<'a> EvalContext<'a> {
    /// the language besides English that criteria are read in, and whether it
    /// comes before English.
    pub(crate) fn text_language(&self) -> Option<(&'static FormulaLocale, bool)> {
        self.currency_coercion.language()
    }

    #[cfg(test)]
    pub(crate) fn criteria_index_enabled(&self) -> bool {
        self.shared_budget
            .as_ref()
            .is_none_or(|budget| budget.criteria_index_enabled.get())
    }

    #[cfg(test)]
    pub(crate) fn note_criteria_index_reads(&self, cells: u64) {
        if let Some(budget) = &self.shared_budget {
            budget
                .criteria_index_reads
                .set(budget.criteria_index_reads.get() + cells);
        }
    }

    pub(crate) fn formula_index_ready(&self, sheet: SheetId, at: CellRef) -> bool {
        self.spill_index
            .is_some_and(|graph| graph.is_formula(sheet, at) && !graph.is_volatile_cell(sheet, at))
            && self.shared_budget.as_ref().is_some_and(|budget| {
                !budget.settling.get()
                    && !budget.spill_round_pending.get()
                    && !budget.pending_formulas.borrow().contains(&(sheet, at))
            })
    }

    pub(crate) fn is_settling(&self) -> bool {
        self.shared_budget
            .as_ref()
            .is_some_and(|budget| budget.settling.get())
    }

    pub fn new(provider: &'a dyn CellProvider, sheet: SheetId) -> Self {
        Self {
            provider,
            sheet,
            cell: None,
            now_serial: None,
            rand_seed: None,
            date_system: provider
                .workbook()
                .map_or(DateSystem::V1900, |workbook| workbook.date_system),
            random_state: Rc::new(Cell::new(None)),
            remaining_cell_visits: Rc::new(Cell::new(MAX_EVALUATION_CELL_VISITS)),
            remaining_text_bytes: Rc::new(Cell::new(MAX_EVALUATION_TEXT_BYTES)),
            exhausted: Rc::new(Cell::new(false)),
            unhandled_budget_errors: Rc::new(Cell::new(0)),
            unsupported_functions: Rc::new(Cell::new(0)),
            uncomputable: Rc::new(RefCell::new(Vec::new())),
            other_workbook: Rc::new(Cell::new(false)),
            defined_name_stack: Rc::new(RefCell::new(Vec::new())),
            defined_name_values: Rc::new(RefCell::new(DefinedNameValues::default())),
            array_depth: Rc::new(Cell::new(0)),
            bindings: Rc::new(RefCell::new(Vec::new())),
            lambda_depth: Rc::new(Cell::new(0)),
            shared_budget: None,
            currency_coercion: provider
                .workbook()
                .map(crate::coercion::CurrencyCoercion::from_workbook)
                .unwrap_or_default(),
            criteria_cache: Rc::new(RefCell::new(CriteriaCache::default())),
            parse_cache: None,
            parsed_definitions: Rc::new(RefCell::new(HashMap::new())),
            name_index: None,
            spill_index: None,
            held_cells: None,
        }
    }

    pub(crate) fn parse_number(&self, raw: &str) -> Option<f64> {
        parse_num(raw).or_else(|| self.currency_coercion.currency_number(raw))
    }

    /// whether a filter of `sheet` has a value chosen, its own or that of a table. Excel then
    /// leaves out every hidden row there, hidden by hand or outside the filter too.
    pub(crate) fn is_filtered(&self, sheet: SheetId) -> bool {
        let read = || {
            self.provider.workbook().is_some_and(|book| {
                let own = book.sheet(sheet).and_then(|it| it.auto_filter.as_ref());
                let mut tables = book.tables.iter();
                own.is_some_and(crate::functions::stats::chooses)
                    || tables.any(|table| table.filtered && table.sheet == sheet)
            })
        };
        match &self.shared_budget {
            Some(budget) => *(budget.filtered.borrow_mut())
                .entry(sheet)
                .or_insert_with(read),
            None => read(),
        }
    }

    /// the hidden rows of `sheet`, all of those in `rows`. the first total of a
    /// recalculation reads its own rows, one that goes beyond them the sheet.
    pub(crate) fn hidden_rows(&self, sheet: SheetId, rows: RangeInclusive<u32>) -> RowSpans {
        let read = |rows: RangeInclusive<u32>| {
            let sheet = self.provider.workbook().and_then(|book| book.sheet(sheet));
            Rc::new(sheet.map_or_else(Vec::new, |sheet| sheet.hidden_row_spans(rows).collect()))
        };
        let Some(budget) = &self.shared_budget else {
            return read(rows);
        };
        let mut sheets = budget.hidden_rows.borrow_mut();
        let (known, spans) = sheets
            .entry(sheet)
            .or_insert_with(|| (rows.clone(), read(rows.clone())));
        if rows.start() < known.start() || known.end() < rows.end() {
            *known = 0..=xlsx_model::MAX_ROWS - 1;
            *spans = read(known.clone());
        }
        Rc::clone(spans)
    }

    pub(crate) fn numeric_operand(&self, raw: &str) -> Option<f64> {
        self.parse_number(raw)
            .or_else(|| crate::coercion::CurrencyCoercion::grouped_number(raw.trim()))
    }

    pub(crate) fn number(&self, value: &CellValue) -> Result<f64, ErrorValue> {
        number_with(value, |raw| self.numeric_operand(raw))
    }

    pub(crate) fn array_number(&self, value: &CellValue) -> Result<f64, ErrorValue> {
        number_with(value, |raw| self.parse_number(raw))
    }

    pub fn with_now(provider: &'a dyn CellProvider, sheet: SheetId, now_serial: f64) -> Self {
        Self {
            provider,
            sheet,
            cell: None,
            now_serial: Some(now_serial),
            rand_seed: None,
            date_system: provider
                .workbook()
                .map_or(DateSystem::V1900, |workbook| workbook.date_system),
            random_state: Rc::new(Cell::new(None)),
            remaining_cell_visits: Rc::new(Cell::new(MAX_EVALUATION_CELL_VISITS)),
            remaining_text_bytes: Rc::new(Cell::new(MAX_EVALUATION_TEXT_BYTES)),
            exhausted: Rc::new(Cell::new(false)),
            unhandled_budget_errors: Rc::new(Cell::new(0)),
            unsupported_functions: Rc::new(Cell::new(0)),
            uncomputable: Rc::new(RefCell::new(Vec::new())),
            other_workbook: Rc::new(Cell::new(false)),
            defined_name_stack: Rc::new(RefCell::new(Vec::new())),
            defined_name_values: Rc::new(RefCell::new(DefinedNameValues::default())),
            array_depth: Rc::new(Cell::new(0)),
            bindings: Rc::new(RefCell::new(Vec::new())),
            lambda_depth: Rc::new(Cell::new(0)),
            shared_budget: None,
            currency_coercion: provider
                .workbook()
                .map(crate::coercion::CurrencyCoercion::from_workbook)
                .unwrap_or_default(),
            criteria_cache: Rc::new(RefCell::new(CriteriaCache::default())),
            parse_cache: None,
            parsed_definitions: Rc::new(RefCell::new(HashMap::new())),
            name_index: None,
            spill_index: None,
            held_cells: None,
        }
    }

    pub(crate) fn with_budget(
        provider: &'a dyn CellProvider,
        sheet: SheetId,
        budget: Rc<EvaluationBudget>,
    ) -> Self {
        Self {
            provider,
            sheet,
            cell: None,
            now_serial: None,
            rand_seed: None,
            date_system: provider
                .workbook()
                .map_or(DateSystem::V1900, |workbook| workbook.date_system),
            random_state: Rc::new(Cell::new(None)),
            remaining_cell_visits: Rc::new(Cell::new(MAX_EVALUATION_CELL_VISITS)),
            remaining_text_bytes: Rc::new(Cell::new(MAX_EVALUATION_TEXT_BYTES)),
            exhausted: Rc::new(Cell::new(false)),
            unhandled_budget_errors: Rc::new(Cell::new(0)),
            unsupported_functions: Rc::new(Cell::new(0)),
            uncomputable: Rc::new(RefCell::new(Vec::new())),
            other_workbook: Rc::new(Cell::new(false)),
            defined_name_stack: Rc::new(RefCell::new(Vec::new())),
            defined_name_values: Rc::new(RefCell::new(DefinedNameValues::default())),
            array_depth: Rc::new(Cell::new(0)),
            bindings: Rc::new(RefCell::new(Vec::new())),
            lambda_depth: Rc::new(Cell::new(0)),
            currency_coercion: budget.currency_coercion.clone(),
            criteria_cache: Rc::clone(&budget.criteria_cache),
            shared_budget: Some(budget),
            parse_cache: None,
            parsed_definitions: Rc::new(RefCell::new(HashMap::new())),
            name_index: None,
            spill_index: None,
            held_cells: None,
        }
    }

    pub(crate) fn for_sheet(&self, sheet: SheetId) -> Self {
        Self {
            provider: self.provider,
            sheet,
            cell: self.cell,
            now_serial: self.now_serial,
            rand_seed: self.rand_seed,
            date_system: self.date_system,
            random_state: Rc::clone(&self.random_state),
            remaining_cell_visits: Rc::clone(&self.remaining_cell_visits),
            remaining_text_bytes: Rc::clone(&self.remaining_text_bytes),
            exhausted: Rc::clone(&self.exhausted),
            unhandled_budget_errors: Rc::clone(&self.unhandled_budget_errors),
            unsupported_functions: Rc::clone(&self.unsupported_functions),
            uncomputable: Rc::clone(&self.uncomputable),
            other_workbook: Rc::clone(&self.other_workbook),
            defined_name_stack: Rc::clone(&self.defined_name_stack),
            defined_name_values: Rc::clone(&self.defined_name_values),
            array_depth: Rc::clone(&self.array_depth),
            bindings: Rc::clone(&self.bindings),
            lambda_depth: Rc::clone(&self.lambda_depth),
            shared_budget: self.shared_budget.clone(),
            currency_coercion: self.currency_coercion.clone(),
            criteria_cache: Rc::clone(&self.criteria_cache),
            parse_cache: self.parse_cache,
            parsed_definitions: Rc::clone(&self.parsed_definitions),
            name_index: self.name_index,
            spill_index: self.spill_index,
            held_cells: self.held_cells,
        }
    }

    pub(crate) fn try_indexed<T>(&self, attempt: impl FnOnce() -> Option<T>) -> Option<T> {
        let cells = self.remaining_cell_visits.get();
        let text = self.remaining_text_bytes.get();
        let exhausted = self.exhausted.get();
        let errors = self.unhandled_budget_errors.get();
        let unsupported = self.unsupported_functions.get();
        let uncomputable = self.uncomputable_checkpoint();
        let random = self.random_state.get();
        let names = self.defined_name_values.borrow().insertions.len();
        let cache = self.criteria_cache.borrow().checkpoint();
        let shared = self.shared_budget.as_ref().map(|budget| {
            (
                budget.remaining.get(),
                budget.text.get(),
                budget.refused.get(),
            )
        });
        let result = attempt();
        if result.is_none() {
            self.remaining_cell_visits.set(cells);
            self.remaining_text_bytes.set(text);
            self.exhausted.set(exhausted);
            self.unhandled_budget_errors.set(errors);
            self.unsupported_functions.set(unsupported);
            self.discard_uncomputable_since(uncomputable);
            self.random_state.set(random);
            self.defined_name_values.borrow_mut().restore(names);
            self.criteria_cache.borrow_mut().restore(cache);
            if let (Some(budget), Some((cells, text, refused))) = (&self.shared_budget, shared) {
                budget.remaining.set(cells);
                budget.text.set(text);
                budget.refused.set(refused);
            }
        }
        result
    }

    /// cell visits this evaluation may still make.
    pub fn remaining_cells(&self) -> u64 {
        self.remaining_cell_visits.get()
    }

    pub(crate) fn can_consume(&self, count: u64) -> bool {
        count <= self.remaining_cell_visits.get()
            && self
                .shared_budget
                .as_ref()
                .is_none_or(|budget| budget.can_consume(count))
    }

    /// whether `consume_text(bytes)` would be granted; charges nothing.
    pub(crate) fn can_consume_text(&self, bytes: u64) -> bool {
        bytes <= self.remaining_text_bytes.get()
            && self
                .shared_budget
                .as_ref()
                .is_none_or(|budget| budget.can_consume_text(bytes))
    }

    pub(crate) fn consume_cells(&self, count: u64) -> bool {
        let remaining = self.remaining_cell_visits.get();
        if count > remaining {
            self.record_budget_error();
            return false;
        }
        if self
            .shared_budget
            .as_ref()
            .is_some_and(|budget| !budget.consume(count))
        {
            self.record_budget_error();
            return false;
        }
        self.remaining_cell_visits.set(remaining - count);
        xlsx_model::progress::tick_n(count);
        true
    }

    /// charge `bytes` of text created or copied, as `consume_cells` charges
    /// cells: text a formula builds is memory the cell budget does not see.
    pub(crate) fn consume_text(&self, bytes: usize) -> bool {
        let bytes = bytes as u64;
        let remaining = self.remaining_text_bytes.get();
        if bytes > remaining
            || self
                .shared_budget
                .as_ref()
                .is_some_and(|budget| !budget.consume_text(bytes))
        {
            self.record_budget_error();
            return false;
        }
        self.remaining_text_bytes.set(remaining - bytes);
        true
    }

    /// charge a value's text before it is kept.
    pub(crate) fn keep_text(&self, value: &CellValue) -> bool {
        match value {
            CellValue::Text { value } => self.consume_text(value.len()),
            _ => true,
        }
    }

    /// next draw in [0, 1) from this context's stream; advances it.
    pub(crate) fn next_random_unit(&self) -> f64 {
        let seed = self
            .random_state
            .get()
            .or(self.rand_seed)
            .unwrap_or_else(next_random_stream)
            .wrapping_add(0x9E37_79B9_7F4A_7C15);
        self.random_state.set(Some(seed));
        let mut z = seed;
        z = (z ^ (z >> 30)).wrapping_mul(0xBF58_476D_1CE4_E5B9);
        z = (z ^ (z >> 27)).wrapping_mul(0x94D0_49BB_1331_11EB);
        ((z ^ (z >> 31)) >> 11) as f64 / (1u64 << 53) as f64
    }

    /// whether this evaluation was refused budget.
    pub fn exhausted(&self) -> bool {
        self.exhausted.get()
    }

    /// readies this context for another formula: a fresh budget and no state
    /// left from the last one, keeping the criteria indexes it built.
    pub fn restart(&self) {
        self.random_state.set(None);
        self.remaining_cell_visits.set(MAX_EVALUATION_CELL_VISITS);
        self.remaining_text_bytes.set(MAX_EVALUATION_TEXT_BYTES);
        self.exhausted.set(false);
        self.unhandled_budget_errors.set(0);
        self.unsupported_functions.set(0);
        self.uncomputable.borrow_mut().clear();
        self.other_workbook.set(false);
        self.defined_name_stack.borrow_mut().clear();
        *self.defined_name_values.borrow_mut() = DefinedNameValues::default();
        self.array_depth.set(0);
        self.bindings.borrow_mut().clear();
        self.lambda_depth.set(0);
    }

    /// `#NUM!`, recorded as a budget error, once this evaluation has been
    /// refused budget, so a loop stops instead of repeating refused work.
    pub(crate) fn within_budget(&self) -> Result<(), ErrorValue> {
        if self.exhausted.get() {
            self.record_budget_error();
            return Err(ErrorValue::Num);
        }
        Ok(())
    }

    pub(crate) fn budget_error_checkpoint(&self) -> u64 {
        self.unhandled_budget_errors.get()
    }

    pub(crate) fn handle_budget_errors_since(&self, checkpoint: u64) {
        self.unhandled_budget_errors
            .set(self.unhandled_budget_errors.get().min(checkpoint));
    }

    pub(crate) fn has_unhandled_budget_error(&self) -> bool {
        self.unhandled_budget_errors.get() != 0
    }

    pub(crate) fn unsupported_checkpoint(&self) -> u64 {
        self.unsupported_functions.get()
    }

    pub(crate) fn handle_unsupported_since(&self, checkpoint: u64) {
        self.unsupported_functions
            .set(self.unsupported_functions.get().min(checkpoint));
    }

    /// whether a function the engine does not implement reached this
    /// evaluation's result, rather than being answered by a handler, or an
    /// uncomputable one was called at all.
    pub fn has_unhandled_unsupported_function(&self) -> bool {
        self.unsupported_functions.get() != 0 || !self.uncomputable.borrow().is_empty()
    }

    /// notes a call the engine cannot compute, offline or at all. unlike
    /// other gaps it survives `IFERROR` and every other handler: what excel
    /// returned for the call is unknown, so no handler's answer is known
    /// either.
    pub(crate) fn record_uncomputable(&self, name: String) {
        self.uncomputable.borrow_mut().push(name);
    }

    /// notes a read of the cell at `at`: an uncomputable call keeping that
    /// cell unevaluated reaches this evaluation too.
    pub(crate) fn note_read(&self, sheet: SheetId, at: CellRef) {
        let Some(functions) = self.held_cells.and_then(|held| held.held(sheet, at)) else {
            return;
        };
        let mut called = self.uncomputable.borrow_mut();
        for name in functions {
            if !called.contains(&name) {
                called.push(name);
            }
        }
    }

    /// whether every read must pass through [`EvalContext::note_read`], so no
    /// index built for other formulas may answer for one.
    pub(crate) fn watches_reads(&self) -> bool {
        self.held_cells.is_some()
    }

    pub(crate) fn uncomputable_checkpoint(&self) -> usize {
        self.uncomputable.borrow().len()
    }

    /// forgets the uncomputable calls since `checkpoint`, for an evaluation
    /// whose value never reaches the result.
    pub(crate) fn discard_uncomputable_since(&self, checkpoint: usize) {
        self.uncomputable.borrow_mut().truncate(checkpoint);
    }

    /// the distinct uncomputable functions called, sorted.
    pub(crate) fn uncomputable_functions(&self) -> Vec<String> {
        let mut names = self.uncomputable.borrow().clone();
        names.sort_unstable();
        names.dedup();
        names
    }

    /// whether this evaluation read another workbook, directly or through a
    /// defined name. the package carries none of its cells, so the result
    /// stands in for nothing, whatever a handler made of the gap.
    pub fn read_other_workbook(&self) -> bool {
        self.other_workbook.get()
    }

    pub(crate) fn record_other_workbook(&self) {
        self.other_workbook.set(true);
        self.record_unsupported_function();
    }

    pub(crate) fn record_unsupported_function(&self) {
        self.unsupported_functions
            .set(self.unsupported_functions.get().saturating_add(1));
    }

    /// marks an array evaluation until the scope drops; a scalar formula
    /// intersects a range only outside every such scope.
    pub(crate) fn array_scope(&self) -> ArrayScope<'_> {
        self.array_depth.set(self.array_depth.get() + 1);
        ArrayScope(&self.array_depth)
    }

    /// whether an array formula, or a function that takes arrays, is evaluated.
    pub(crate) fn in_array(&self) -> bool {
        self.array_depth.get() > 0
    }

    fn intersects(&self) -> bool {
        self.cell.is_some() && self.array_depth.get() == 0
    }

    fn record_budget_error(&self) {
        self.exhausted.set(true);
        self.unhandled_budget_errors
            .set(self.unhandled_budget_errors.get().saturating_add(1));
    }

    pub(crate) fn binding_depth(&self) -> usize {
        self.bindings.borrow().len()
    }

    /// bind a `LET` name or `LAMBDA` parameter; `false` once the formula holds
    /// as many as it may.
    pub(crate) fn push_binding(&self, binding: Binding) -> bool {
        let mut bindings = self.bindings.borrow_mut();
        if bindings.len() >= MAX_BINDINGS {
            return false;
        }
        bindings.push(binding);
        true
    }

    pub(crate) fn truncate_bindings(&self, depth: usize) {
        self.bindings.borrow_mut().truncate(depth);
    }

    /// innermost binding for `name`, so a `LAMBDA` parameter shadows an outer
    /// `LET` name and both shadow a defined name.
    pub(crate) fn binding(&self, name: &str) -> Option<Binding> {
        self.bindings
            .borrow()
            .iter()
            .rev()
            .find(|binding| binding.matches(name))
            .cloned()
    }

    pub(crate) fn enter_lambda(&self) -> bool {
        let depth = self.lambda_depth.get();
        if depth >= MAX_LAMBDA_DEPTH {
            return false;
        }
        #[cfg(test)]
        LAMBDA_CALLS.with(|count| count.set(count.get() + 1));
        self.lambda_depth.set(depth + 1);
        true
    }

    pub(crate) fn leave_lambda(&self) {
        self.lambda_depth
            .set(self.lambda_depth.get().saturating_sub(1));
    }

    /// evaluate a bound definition with the name held on the re-entry stack.
    fn inside_defined_name<T>(
        &self,
        binding: &DefinedNameBinding,
        evaluate_definition: impl FnOnce(&Expr, &EvalContext<'_>) -> T,
    ) -> T {
        self.defined_name_stack
            .borrow_mut()
            .push(binding.key.clone());
        let value = evaluate_definition(&binding.expression, &self.for_sheet(binding.sheet));
        self.defined_name_stack.borrow_mut().pop();
        value
    }

    fn parsed_definition(&self, owner: SheetId, formula: &str) -> Option<Arc<Expr>> {
        if let Some(cache) = self.parse_cache {
            return parse_definition_cached(cache, formula, &|first, last| {
                self.is_sheet_span(owner, first, last)
            });
        }
        {
            let definitions = self.parsed_definitions.borrow();
            let lookup = |sheet| {
                definitions
                    .get(&sheet)
                    .and_then(|formulas| formulas.get(formula))
            };
            if let Some(expression) = lookup(None).or_else(|| lookup(Some(owner))) {
                return Some(Arc::clone(expression));
            }
        }
        #[cfg(test)]
        DEFINED_NAME_PARSES.with(|count| count.set(count.get() + 1));
        let (expression, contextual) = parse_with_span_tracking(formula, &|first, last| {
            self.is_sheet_span(owner, first, last)
        });
        let expression = expression.or_else(|| released_definition(formula))?;
        self.parsed_definitions
            .borrow_mut()
            .entry(contextual.then_some(owner))
            .or_default()
            .insert(formula.to_owned(), Arc::clone(&expression));
        Some(expression)
    }

    pub(crate) fn parse_formula(&self, owner: SheetId, formula: &str) -> Option<Arc<Expr>> {
        let is_span = |first: &str, last: &str| self.is_sheet_span(owner, first, last);
        match self.parse_cache {
            Some(cache) => parse_cached(cache, formula, &is_span),
            None => parse_with_sheet_span(formula, Some(&is_span))
                .ok()
                .map(Arc::new),
        }
    }

    fn is_sheet_span(&self, owner: SheetId, first: &str, last: &str) -> bool {
        self.provider.sheet_id(first).is_some()
            && self.provider.sheet_id(last).is_some()
            && match self.name_index {
                Some(graph) => graph.defined_name(owner, first),
                None => self.provider.defined_name(owner, first),
            }
            .is_none()
    }
}

/// one stream per unseeded context, so sibling cells draw different values and
/// each recalc re-draws; a process that evaluates in the same order replays the
/// same draws.
fn next_random_stream() -> u64 {
    static NEXT_STREAM: AtomicU64 = AtomicU64::new(0);
    NEXT_STREAM.fetch_add(0x2545_F491_4F6C_DD1D, Ordering::Relaxed)
}

/// Sheet-independent ASTs shared by graph build and recalculation.
pub(crate) type ParseCache = Mutex<HashMap<String, Arc<Expr>>>;
type ParsedDefinitions = HashMap<Option<SheetId>, HashMap<String, Arc<Expr>>>;

pub(crate) fn parse_cached(
    cache: &ParseCache,
    src: &str,
    is_span: &SheetSpan<'_>,
) -> Option<Arc<Expr>> {
    if let Some(expr) = cache.lock().expect("parse cache poisoned").get(src) {
        return Some(Arc::clone(expr));
    }
    let (expr, contextual) = parse_with_span_tracking(src, is_span);
    let expr = expr?;
    if !contextual {
        cache
            .lock()
            .expect("parse cache poisoned")
            .insert(src.to_string(), Arc::clone(&expr));
    }
    Some(expr)
}

pub(crate) fn parse_definition_cached(
    cache: &ParseCache,
    source: &str,
    is_span: &SheetSpan<'_>,
) -> Option<Arc<Expr>> {
    parse_cached(cache, source, is_span).or_else(|| released_definition(source))
}

fn released_definition(source: &str) -> Option<Arc<Expr>> {
    parse_released_definition(source).ok().map(Arc::new)
}

fn parse_with_span_tracking(src: &str, is_span: &SheetSpan<'_>) -> (Option<Arc<Expr>>, bool) {
    let contextual = Cell::new(false);
    let expr = parse_with_sheet_span(
        src,
        Some(&|first, last| {
            contextual.set(true);
            is_span(first, last)
        }),
    )
    .ok()
    .map(Arc::new);
    (expr, contextual.get())
}

pub(crate) fn err(value: ErrorValue) -> CellValue {
    CellValue::Error { value }
}

pub(crate) fn num(value: f64) -> CellValue {
    if value.is_finite() {
        CellValue::Number { value }
    } else {
        err(ErrorValue::Num)
    }
}

/// text a formula built, charged to the text budget.
pub(crate) fn text(ctx: &EvalContext<'_>, value: impl Into<String>) -> CellValue {
    let value = value.into();
    if value.chars().count() > MAX_CELL_TEXT_CHARS {
        err(ErrorValue::Value)
    } else {
        kept(ctx, CellValue::Text { value })
    }
}

/// text whose bytes were charged before it was built.
pub(crate) fn text_unmetered(value: String) -> CellValue {
    if value.chars().count() > MAX_CELL_TEXT_CHARS {
        err(ErrorValue::Value)
    } else {
        CellValue::Text { value }
    }
}

/// `value` once its text is charged, or the budget error in its place.
pub(crate) fn kept(ctx: &EvalContext<'_>, value: CellValue) -> CellValue {
    if ctx.keep_text(&value) {
        value
    } else {
        err(ErrorValue::Num)
    }
}

pub(crate) fn boolean(value: bool) -> CellValue {
    CellValue::Bool { value }
}

fn is_grouped_formula(source: &str, ctx: &EvalContext<'_>) -> bool {
    let source = formula_source(source.trim()).trim();
    if !source.starts_with('(') || !source.ends_with(')') {
        return false;
    }
    let is_span = |first: &str, last: &str| ctx.is_sheet_span(ctx.sheet, first, last);
    let Ok(tokens) = lex_for_evaluation(source, Some(&is_span)) else {
        return false;
    };
    let mut depth = 0;
    for token in tokens {
        match token.kind {
            TokKind::LParen => depth += 1,
            TokKind::RParen => {
                depth -= 1;
                if depth == 0 {
                    return token.end == source.len();
                }
            }
            _ => {}
        }
    }
    false
}

pub(crate) fn evaluate_cell_formula(
    expr: &Expr,
    ctx: &EvalContext<'_>,
    source: Option<&str>,
) -> CellValue {
    if let Some(value) = crate::functions::sheets_value(expr) {
        return evaluate(value, ctx);
    }
    if let Expr::FuncCall {
        func: Some(func),
        args,
        ..
    } = expr
        && ctx.array_depth.get() == 0
        && let Some(value) = call_over_constants(func, args, ctx)
    {
        return value;
    }
    let Expr::Binary {
        op: op @ (BinaryOp::Add | BinaryOp::Sub),
        lhs,
        rhs,
    } = expr
    else {
        return evaluate(expr, ctx);
    };

    const RELATIVE_TOLERANCE: f64 = 4.0 * f64::EPSILON;
    eval_binary(lhs, rhs, ctx, |lv, rv| {
        apply_arithmetic(lv, rv, ctx, |a, b| {
            let result = arithmetic(*op, a, b);
            if let CellValue::Number { value } = result
                && a.is_finite()
                && b.is_finite()
                && value != 0.0
                && value.abs() <= RELATIVE_TOLERANCE * a.abs().max(b.abs())
                && source.is_some_and(|s| !is_grouped_formula(s, ctx))
            {
                return num(0.0);
            }
            result
        })
    })
}

/// whether `expr` is a number, one cell, or an operation on these.
pub(crate) fn single(expr: &Expr) -> bool {
    match expr {
        Expr::Number(_) | Expr::Ref { .. } => true,
        Expr::Unary { expr, .. } | Expr::Percent(expr) => single(expr),
        Expr::Binary { lhs, rhs, .. } => single(lhs) && single(rhs),
        _ => false,
    }
}

/// MMULT, SERIESSUM and INDEX read a written array constant whole when the call
/// is all the cell holds. `None` leaves every other shape to [`evaluate`].
fn call_over_constants(func: &Func, args: &[Expr], ctx: &EvalContext<'_>) -> Option<CellValue> {
    fn written(expr: &Expr) -> bool {
        match expr {
            Expr::Number(_) | Expr::Text(_) | Expr::Bool(_) | Expr::Error(_) => true,
            Expr::Unary { expr, .. } => matches!(**expr, Expr::Number(_)),
            _ => false,
        }
    }
    fn constant(expr: &Expr) -> bool {
        matches!(expr, Expr::ArrayLiteral { values, .. } if values.iter().all(written))
    }
    fn read(expr: &Expr) -> bool {
        constant(expr) || matches!(expr, Expr::Range { .. }) || single(expr)
    }
    fn place(expr: &Expr) -> bool {
        match expr {
            Expr::Number(value) => *value >= 1.0,
            Expr::Unary { op, expr } if matches!(**expr, Expr::Number(_)) => *op != UnaryOp::Neg,
            _ => single(expr),
        }
    }
    /// one place alone counts only along a single row or column.
    fn places_fit(source: &Expr, places: &[Expr]) -> bool {
        let Expr::ArrayLiteral { cols, values } = source else {
            return false;
        };
        let line = *cols == 1 || *cols == values.len();
        (places.len() == 2 || places.len() == 1 && line) && places.iter().all(place)
    }
    match (func, args) {
        (Func::Mmult, [left, right])
            if (constant(left) || constant(right)) && read(left) && read(right) =>
        {
            Some(crate::functions::math::mmult_over_constants(args, ctx))
        }
        (Func::SeriesSum, [x, n, m, coefficients])
            if constant(coefficients) && [x, n, m].into_iter().all(single) =>
        {
            Some(crate::functions::math::seriessum_over_constants(args, ctx))
        }
        (Func::Index, [source, places @ ..]) if constant(source) && places_fit(source, places) => {
            let unsupported = ctx.unsupported_checkpoint();
            let mut picked = vec![source.clone()];
            for place in places {
                match evaluate(place, ctx) {
                    CellValue::Number { value } if value >= 1.0 => picked.push(Expr::Number(value)),
                    _ => {
                        ctx.handle_unsupported_since(unsupported);
                        return None;
                    }
                }
            }
            Some(evaluate_array(&Expr::func_call("INDEX", picked), ctx).into_scalar())
        }
        _ => None,
    }
}

/// evaluate an expression against a cell provider.
pub fn evaluate(expr: &Expr, ctx: &EvalContext<'_>) -> CellValue {
    match expr {
        Expr::Number(n) => num(*n),
        Expr::Text(s) => kept(ctx, CellValue::Text { value: s.clone() }),
        Expr::Bool(b) => CellValue::Bool { value: *b },
        Expr::Error(e) => err(*e),
        Expr::Ref { sheet, cell } => resolve_ref(sheet, *cell, ctx),
        Expr::Range { .. } | Expr::ColumnRange { .. } | Expr::RowRange { .. } => {
            match as_area(expr, ctx) {
                Some(area) => intersect(area, ctx),
                None => err(ErrorValue::Value),
            }
        }
        Expr::RangeJoin { start, end } => match range_join_area(start, end, ctx) {
            Ok(area) => intersect(area, ctx),
            Err(error) => err(error),
        },
        Expr::TableRef { table, spec } => match table_area(table, spec, ctx) {
            Ok(area) => intersect(area, ctx),
            Err(error) => err(error),
        },
        Expr::Name { scope, name } => match bound(scope, name, ctx) {
            Some(binding) => kept(ctx, binding.scalar()),
            None => evaluate_defined_name(scope, name, ctx),
        },
        Expr::Unary { op, expr } => coerced(&evaluate(expr, ctx), ctx, |v| apply_unary(*op, v)),
        Expr::Binary { op, lhs, rhs } => {
            eval_binary(lhs, rhs, ctx, |lv, rv| apply_binary(*op, lv, rv, ctx))
        }
        Expr::Percent(inner) => coerced(&evaluate(inner, ctx), ctx, apply_percent),
        Expr::Literal(value) => kept(ctx, normalize_provider_value(value.clone())),
        Expr::ArrayLiteral { .. } => crate::array::evaluate_array(expr, ctx).into_scalar(),
        Expr::FuncCall { func, name, args } => match func {
            Some(_)
                if crate::array::is_array_builtin(name) && crate::array::args_need_array(args) =>
            {
                evaluate_array(expr, ctx).into_scalar()
            }
            Some(f) => f.call(args, ctx),
            None if crate::array::is_array_builtin(name) => evaluate_array(expr, ctx).into_scalar(),
            None => err(unimplemented_call(name, ctx)),
        },
    }
}

/// a call to a function the engine has no implementation for. one no
/// offline engine can compute is `#VALUE!`, what excel shows without the
/// service it needs; any other name is excel's own `#NAME?`. the engine
/// cannot tell a typo from a function excel knows, so either call survives a
/// handler, whose answer is known no better than the call's.
pub(crate) fn unimplemented_call(name: &str, ctx: &EvalContext<'_>) -> ErrorValue {
    match crate::functions::uncomputable(name) {
        Some(name) => {
            ctx.record_uncomputable(name);
            ErrorValue::Value
        }
        None => {
            ctx.record_unsupported_function();
            ctx.record_uncomputable(crate::functions::bare_name(name).to_owned());
            ErrorValue::Name
        }
    }
}

/// a reference read as one value. a scalar formula takes the cell on its own
/// row or column, as excel's implicit intersection does; `#VALUE!` when there
/// is none, and always inside array evaluation.
fn intersect(area: Area, ctx: &EvalContext<'_>) -> CellValue {
    let along = |start: u32, len: usize, at: Option<u32>| match len {
        1 => Some(0),
        _ => at
            .filter(|at| (start..start.saturating_add(len as u32)).contains(at))
            .map(|at| (at - start) as usize),
    };
    let at = ctx.cell.filter(|_| ctx.intersects());
    let row = along(area.start.row, area.rows, at.map(|at| at.row));
    let col = along(area.start.col, area.cols, at.map(|at| at.col));
    match (row, col) {
        (Some(row), Some(col)) => area.get(ctx, row, col).unwrap_or_else(err),
        _ => err(ErrorValue::Value),
    }
}

/// a defined name identified by the sheet its lookup resolved against.
type DefinedNameKey = (SheetId, String);

/// each name's value, whether it reached an engine gap, and the uncomputable
/// functions it called, per intersection mode.
#[derive(Default)]
struct DefinedNameValues {
    values: HashMap<(DefinedNameKey, bool), (CellValue, bool, Vec<String>)>,
    insertions: Vec<(DefinedNameKey, bool)>,
}

impl DefinedNameValues {
    fn restore(&mut self, checkpoint: usize) {
        while self.insertions.len() > checkpoint {
            if let Some(key) = self.insertions.pop() {
                self.values.remove(&key);
            }
        }
    }
}

/// a defined name resolved to its parsed definition plus the sheet that
/// definition's unqualified refs bind to.
struct DefinedNameBinding {
    key: DefinedNameKey,
    expression: Arc<Expr>,
    sheet: SheetId,
}

/// [`read_defined_name`], but `[0]!Name` keeps its saved result where the
/// workbook has no such name or its definition cannot be read.
fn bind_defined_name(
    key: DefinedNameKey,
    name: &str,
    ctx: &EvalContext<'_>,
) -> Result<DefinedNameBinding, ErrorValue> {
    let binding = read_defined_name(key, name, ctx);
    if binding.is_err() && name.starts_with("[0]!") {
        ctx.record_other_workbook();
    }
    binding
}

/// a name's value is stable for the life of a context, so each one is expanded
/// at most once per intersection mode: without the memo a chain of `A=B+B`
/// definitions costs 2^n. a hit replays the engine gap the expansion recorded,
/// which a handler may have cleared since.
fn evaluate_defined_name(scope: &Option<String>, name: &str, ctx: &EvalContext<'_>) -> CellValue {
    let key = match defined_name_key(scope, name, ctx) {
        Ok(key) => key,
        Err(error) => return err(error),
    };
    let memo = (key, ctx.intersects());
    if let Some((cached, gap, uncomputable)) = ctx.defined_name_values.borrow().values.get(&memo) {
        if *gap {
            ctx.record_unsupported_function();
        }
        for name in uncomputable {
            ctx.record_uncomputable(name.clone());
        }
        return cached.clone();
    }
    let (key, intersects) = memo;
    let binding = match bind_defined_name(key, name, ctx) {
        Ok(binding) => binding,
        Err(error) => return err(error),
    };
    let checkpoint = ctx.unsupported_checkpoint();
    let called = ctx.uncomputable_checkpoint();
    let value = ctx.inside_defined_name(&binding, evaluate);
    let gap = ctx.unsupported_checkpoint() > checkpoint;
    let uncomputable = ctx
        .uncomputable
        .borrow()
        .get(called..)
        .map(<[String]>::to_vec)
        .unwrap_or_default();
    let mut names = ctx.defined_name_values.borrow_mut();
    let memo = (binding.key, intersects);
    names.insertions.push(memo.clone());
    names
        .values
        .insert(memo, (value.clone(), gap, uncomputable));
    value
}

fn defined_name_key(
    scope: &Option<String>,
    name: &str,
    ctx: &EvalContext<'_>,
) -> Result<DefinedNameKey, ErrorValue> {
    let lookup_sheet = resolve_sheet(scope, ctx).ok_or(ErrorValue::Ref)?;
    Ok((lookup_sheet, name.to_lowercase()))
}

/// Parses a name's definition, refusing re-entry, and charges the work budget.
fn read_defined_name(
    key: DefinedNameKey,
    name: &str,
    ctx: &EvalContext<'_>,
) -> Result<DefinedNameBinding, ErrorValue> {
    {
        let stack = ctx.defined_name_stack.borrow();
        if stack.contains(&key) {
            return Err(ErrorValue::Name);
        }
        if stack.len() >= MAX_DEFINED_NAME_DEPTH {
            return Err(ErrorValue::Num);
        }
    }
    if !ctx.consume_cells(1) {
        return Err(ErrorValue::Num);
    }
    let defined = match ctx.name_index {
        Some(graph) => graph.defined_name(key.0, name),
        None => ctx.provider.defined_name(key.0, name),
    }
    .ok_or(ErrorValue::Name)?;
    let formula = defined
        .formula
        .strip_prefix('=')
        .unwrap_or(&defined.formula);
    let sheet = defined.local_sheet.unwrap_or(key.0);
    let expression = ctx.parsed_definition(sheet, formula).ok_or_else(|| {
        if mentions_workbook_index(formula) {
            ctx.record_other_workbook();
        } else if formula.contains('[') {
            ctx.record_unsupported_function();
        }
        ErrorValue::Name
    })?;
    if reads_other_workbook(&expression) {
        ctx.record_other_workbook();
    }
    #[cfg(test)]
    DEFINED_NAME_EXPANSIONS.with(|count| count.set(count.get() + 1));
    Ok(DefinedNameBinding {
        key,
        expression,
        sheet,
    })
}

/// the `LET`/`LAMBDA` binding a bare name stands for, if any. a sheet
/// qualifier always means a defined name.
pub(crate) fn bound(scope: &Option<String>, name: &str, ctx: &EvalContext<'_>) -> Option<Binding> {
    match scope {
        Some(_) => None,
        None => ctx.binding(name),
    }
}

/// resolve a possibly sheet-qualified cell reference to its stored value.
pub(crate) fn resolve_ref(
    sheet: &Option<String>,
    cell: CellRef,
    ctx: &EvalContext<'_>,
) -> CellValue {
    let Some(sid) = resolve_sheet(sheet, ctx) else {
        return err(ErrorValue::Ref);
    };
    if !ctx.consume_cells(1) {
        return err(ErrorValue::Num);
    }
    ctx.note_read(sid, cell);
    kept(
        ctx,
        normalize_cow(ctx.provider.value_cow(sid, cell)).into_owned(),
    )
}

/// resolve a possibly sheet-qualified name to its sheet id (`None` -> the
/// context sheet). returns `None` only when a named sheet does not exist.
pub(crate) fn resolve_sheet(sheet: &Option<String>, ctx: &EvalContext<'_>) -> Option<SheetId> {
    match sheet {
        Some(name) if is_path_qualifier(name) => missing_sheet(name, ctx),
        Some(name) => ctx
            .provider
            .sheet_id(name)
            .or_else(|| missing_sheet(name, ctx)),
        None => Some(ctx.sheet),
    }
}

/// a sheet qualifier the workbook does not hold. one that names another
/// workbook (`[1]Sheet`; a sheet name cannot contain `[`) is an engine gap,
/// since the package carries none of that workbook's cells.
fn missing_sheet(name: &str, ctx: &EvalContext<'_>) -> Option<SheetId> {
    if names_other_workbook(name) {
        ctx.record_other_workbook();
    } else if name.contains('[') {
        ctx.record_unsupported_function();
    }
    None
}

pub(crate) fn apply_unary(op: UnaryOp, v: &CellValue) -> CellValue {
    // the lotus-style leading `+` passes its operand through whatever it is,
    // so `+A1` on text is that text; only negation needs a number
    if op == UnaryOp::Plus {
        return v.clone();
    }
    match to_number(v) {
        Ok(n) => num(-n),
        Err(e) => err(e),
    }
}

pub(crate) fn apply_percent(v: &CellValue) -> CellValue {
    match to_number(v) {
        Ok(n) => num(n / 100.0),
        Err(e) => err(e),
    }
}

fn eval_binary(
    lhs: &Expr,
    rhs: &Expr,
    ctx: &EvalContext<'_>,
    apply: impl FnOnce(&CellValue, &CellValue) -> CellValue,
) -> CellValue {
    let lv = evaluate(lhs, ctx);
    if let CellValue::Error { value } = lv {
        return err(value);
    }
    let rv = evaluate(rhs, ctx);
    if let CellValue::Error { value } = rv {
        return err(value);
    }
    apply(&lv, &rv)
}

/// the operator itself, over values already evaluated; errors propagate
/// leftmost-first.
pub(crate) fn apply_binary(
    op: BinaryOp,
    lv: &CellValue,
    rv: &CellValue,
    ctx: &EvalContext<'_>,
) -> CellValue {
    if let CellValue::Error { value } = lv {
        return err(*value);
    }
    if let CellValue::Error { value } = rv {
        return err(*value);
    }
    match op {
        BinaryOp::Add | BinaryOp::Sub | BinaryOp::Mul | BinaryOp::Div | BinaryOp::Pow => {
            apply_arithmetic(lv, rv, ctx, |a, b| arithmetic(op, a, b))
        }
        BinaryOp::Concat => {
            let a = match to_text(lv) {
                Ok(s) => s,
                Err(e) => return err(e),
            };
            let b = match to_text(rv) {
                Ok(s) => s,
                Err(e) => return err(e),
            };
            if !ctx.consume_text(a.len() + b.len()) {
                return err(ErrorValue::Num);
            }
            text_unmetered(a + &b)
        }
        _ => compare(op, lv, rv),
    }
}

fn apply_arithmetic(
    lv: &CellValue,
    rv: &CellValue,
    ctx: &EvalContext<'_>,
    apply: impl FnOnce(f64, f64) -> CellValue,
) -> CellValue {
    let a = match operand(lv, ctx) {
        Ok(n) => n,
        Err(e) => return err(e),
    };
    let b = match operand(rv, ctx) {
        Ok(n) => n,
        Err(e) => return err(e),
    };
    apply(a, b)
}

/// excel reads date text as a number through the author's locale, which the
/// file does not record, so failing to coerce such text is an engine gap
/// rather than `#VALUE!`.
fn date_text_gap(operand: &CellValue, ctx: &EvalContext<'_>) {
    if let CellValue::Text { value } = operand
        && crate::functions::datetime::is_date_text(value)
    {
        ctx.record_unsupported_function();
    }
}

fn operand(value: &CellValue, ctx: &EvalContext<'_>) -> Result<f64, ErrorValue> {
    ctx.number(value).or_else(|error| {
        year_first_serial(value, ctx).ok_or_else(|| {
            date_text_gap(value, ctx);
            error
        })
    })
}

/// text that spells a date year first, as the serial an operator reads.
fn year_first_serial(value: &CellValue, ctx: &EvalContext<'_>) -> Option<f64> {
    match value {
        CellValue::Text { value } => {
            crate::functions::datetime::year_first_date_text(value, ctx.date_system)
        }
        _ => None,
    }
}

/// a numeric operator over one value; see [`date_text_gap`].
pub(crate) fn coerced(
    value: &CellValue,
    ctx: &EvalContext<'_>,
    apply: impl Fn(&CellValue) -> CellValue,
) -> CellValue {
    let result = apply(value);
    if matches!(
        result,
        CellValue::Error {
            value: ErrorValue::Value
        }
    ) {
        if let Ok(serial) = ctx
            .number(value)
            .or_else(|_| year_first_serial(value, ctx).ok_or(ErrorValue::Value))
        {
            return apply(&num(serial));
        }
        date_text_gap(value, ctx);
    }
    result
}

/// `base` to the power of `exponent`. excel gives `#NUM!` for zero to the power
/// of zero, where ieee arithmetic gives 1, and `#DIV/0!` for a negative power
/// that is too large, as every negative power of zero is. an odd root of a
/// negative number is negative, as in `(-8)^(1/3)`.
pub(crate) fn raised(base: f64, exponent: f64) -> CellValue {
    let power = if base < 0.0 && is_odd_root(exponent) {
        -fmath::pow(-base, exponent)
    } else {
        fmath::pow(base, exponent)
    };
    if power.is_infinite() && exponent < 0.0 {
        err(ErrorValue::Div0)
    } else if power.is_finite() && (base != 0.0 || exponent != 0.0) {
        num(power)
    } else {
        err(ErrorValue::Num)
    }
}

/// whether `exponent` is one over an odd whole number.
fn is_odd_root(exponent: f64) -> bool {
    let root = (1.0 / exponent).round();
    (root % 2.0).abs() == 1.0 && 1.0 / root == exponent
}

fn arithmetic(op: BinaryOp, a: f64, b: f64) -> CellValue {
    match op {
        BinaryOp::Add => num(a + b),
        BinaryOp::Sub => num(a - b),
        BinaryOp::Mul => num(a * b),
        BinaryOp::Div => {
            if b == 0.0 {
                err(ErrorValue::Div0)
            } else {
                num(a / b)
            }
        }
        BinaryOp::Pow => raised(a, b),
        _ => unreachable!("non-arithmetic op"),
    }
}

pub(crate) fn compare(op: BinaryOp, lv: &CellValue, rv: &CellValue) -> CellValue {
    use std::cmp::Ordering::*;
    let ord = match (lv, rv) {
        (CellValue::Number { value: x }, CellValue::Number { value: y }) => cmp_numbers(*x, *y),
        _ => cmp_values(lv, rv),
    };
    let result = match op {
        BinaryOp::Eq => ord == Equal,
        BinaryOp::Ne => ord != Equal,
        BinaryOp::Lt => ord == Less,
        BinaryOp::Le => ord != Greater,
        BinaryOp::Gt => ord == Greater,
        BinaryOp::Ge => ord != Less,
        _ => unreachable!("non-comparison op"),
    };
    CellValue::Bool { value: result }
}

/// the comparison operators take both numbers at fifteen significant digits,
/// so 0.1 * 3 = 0.3; lookups and criteria compare every bit. two numbers more
/// than one unit of that digit apart keep their order without the digits.
fn cmp_numbers(x: f64, y: f64) -> std::cmp::Ordering {
    let exact = x.partial_cmp(&y).unwrap_or(std::cmp::Ordering::Equal);
    if exact.is_ne() && (x - y).abs() <= 1e-14 * x.abs() && fifteen(x) == fifteen(y) {
        return std::cmp::Ordering::Equal;
    }
    exact
}

/// excel cross-type ordering: number < text < bool; blanks adopt the other
/// operand's type (0 / "" / false); text compares case-insensitively.
pub(crate) fn cmp_values(a: &CellValue, b: &CellValue) -> std::cmp::Ordering {
    use CellValue::*;
    use std::cmp::Ordering::Equal;
    match (a, b) {
        (Number { value: x }, Number { value: y }) => x.partial_cmp(y).unwrap_or(Equal),
        (Text { value: x }, Text { value: y }) => cmp_text(x, y),
        (Bool { value: x }, Bool { value: y }) => x.cmp(y),
        (Empty, Empty) => Equal,
        (Empty, Number { value: y }) => 0.0_f64.partial_cmp(y).unwrap_or(Equal),
        (Number { value: x }, Empty) => x.partial_cmp(&0.0).unwrap_or(Equal),
        (Empty, Text { value: y }) => cmp_text("", y),
        (Text { value: x }, Empty) => cmp_text(x, ""),
        (Empty, Bool { value: y }) => false.cmp(y),
        (Bool { value: x }, Empty) => x.cmp(&false),
        _ => type_rank(a).cmp(&type_rank(b)),
    }
}

pub(crate) fn cmp_text(a: &str, b: &str) -> std::cmp::Ordering {
    a.to_lowercase()
        .chars()
        .map(collation_key)
        .cmp(b.to_lowercase().chars().map(collation_key))
}

/// excel orders text by a collation rather than by code point: punctuation
/// and symbols come before digits, and digits before letters. that is what
/// puts `[Person_1]` above `[Person_10]`, where `]` against `0` would not.
fn collation_key(ch: char) -> (u8, char) {
    let class = if ch.is_alphabetic() {
        2
    } else if ch.is_numeric() {
        1
    } else {
        0
    };
    (class, ch)
}

fn type_rank(v: &CellValue) -> u8 {
    match v {
        CellValue::Empty | CellValue::Number { .. } => 0,
        CellValue::Text { .. } => 1,
        CellValue::Bool { .. } => 2,
        CellValue::Error { .. } => 3,
    }
}

/// coerce a value to a number for arithmetic. numeric text coerces (excel),
/// non-numeric text is #VALUE!, errors propagate.
pub(crate) fn to_number(v: &CellValue) -> Result<f64, ErrorValue> {
    number_with(v, parse_num)
}

fn number_with(v: &CellValue, parse: impl FnOnce(&str) -> Option<f64>) -> Result<f64, ErrorValue> {
    match v {
        CellValue::Empty => Ok(0.0),
        CellValue::Number { value } if value.is_finite() => Ok(*value),
        CellValue::Number { .. } => Err(ErrorValue::Num),
        CellValue::Bool { value } => Ok(if *value { 1.0 } else { 0.0 }),
        CellValue::Text { value } => parse(value).ok_or(ErrorValue::Value),
        CellValue::Error { value } => Err(*value),
    }
}

pub(crate) fn to_text(v: &CellValue) -> Result<String, ErrorValue> {
    match v {
        CellValue::Empty => Ok(String::new()),
        CellValue::Number { value } => Ok(format_number(*value)),
        CellValue::Bool { value } => Ok(if *value { "TRUE" } else { "FALSE" }.to_string()),
        CellValue::Text { value } => Ok(value.clone()),
        CellValue::Error { value } => Err(*value),
    }
}

pub(crate) fn to_bool(v: &CellValue) -> Result<bool, ErrorValue> {
    match v {
        CellValue::Empty => Ok(false),
        CellValue::Bool { value } => Ok(*value),
        CellValue::Number { value } => Ok(*value != 0.0),
        CellValue::Text { value } => {
            if value.eq_ignore_ascii_case("true") {
                Ok(true)
            } else if value.eq_ignore_ascii_case("false") {
                Ok(false)
            } else {
                Err(ErrorValue::Value)
            }
        }
        CellValue::Error { value } => Err(*value),
    }
}

pub(crate) fn parse_num(s: &str) -> Option<f64> {
    let mut body = s.trim();
    let mut percents = 0;
    while let Some(rest) = body.strip_suffix('%') {
        body = rest.trim_end();
        percents += 1;
    }
    let value = match body.parse::<f64>() {
        Ok(value) => value.is_finite().then_some(value),
        Err(_) => parse_mixed_fraction(body).or_else(|| parse_clock(body)),
    };
    value.map(|value| (0..percents).fold(value, |value, _| value / 100.0))
}

/// a mixed number — `"1 1/4"` — as excel coerces it. a bare `"1/4"` is not
/// one: excel reads that as a date, so it stays for the caller to refuse.
fn parse_mixed_fraction(s: &str) -> Option<f64> {
    let (whole, fraction) = s.split_once(' ')?;
    let (numerator, denominator) = fraction.trim_start().split_once('/')?;
    let digits = |text: &str| {
        (!text.is_empty() && text.bytes().all(|byte| byte.is_ascii_digit()))
            .then(|| text.parse::<f64>().ok())
            .flatten()
    };
    let (sign, whole) = match whole.strip_prefix('-') {
        Some(rest) => (-1.0, rest),
        None => (1.0, whole.strip_prefix('+').unwrap_or(whole)),
    };
    let whole = digits(whole)?;
    let numerator = digits(numerator)?;
    let denominator = digits(denominator).filter(|value| *value != 0.0)?;
    Some(sign * (whole + numerator / denominator)).filter(|value| value.is_finite())
}

/// a text time — `"0:15"`, `"12:30:45"`, either with a meridiem — as the
/// fraction of a day excel coerces it to.
pub(crate) fn parse_clock(s: &str) -> Option<f64> {
    if !s.contains(':') {
        return None;
    }
    let (body, pm) = match s.to_ascii_uppercase() {
        upper if upper.ends_with("AM") => (s[..s.len() - 2].trim_end(), Some(false)),
        upper if upper.ends_with("PM") => (s[..s.len() - 2].trim_end(), Some(true)),
        _ => (s, None),
    };
    let mut parts = body.split(':');
    let hour: f64 = parts.next()?.trim().parse().ok()?;
    let minute: f64 = parts.next()?.trim().parse().ok()?;
    let second: f64 = match parts.next() {
        Some(text) => text.trim().parse().ok()?,
        None => 0.0,
    };
    if parts.next().is_some() || !(0.0..60.0).contains(&minute) || !(0.0..60.0).contains(&second) {
        return None;
    }
    if hour < 0.0 || hour.fract() != 0.0 || minute.fract() != 0.0 {
        return None;
    }
    let hour = match pm {
        Some(_) if !(1.0..=12.0).contains(&hour) => return None,
        Some(true) if hour < 12.0 => hour + 12.0,
        Some(false) if hour == 12.0 => 0.0,
        _ => hour,
    };
    Some((hour * 3600.0 + minute * 60.0 + second) / 86400.0).filter(|day| day.is_finite())
}

/// the longest plain form, sign excluded, excel writes for a number in text;
/// a longer one switches to scientific notation.
const PLAIN_TEXT_CHARS: usize = 20;

/// a number as excel writes it into text: rounded to 15 significant digits
/// without trailing zeros, plain unless that takes more than
/// [`PLAIN_TEXT_CHARS`] characters, then scientific with a signed exponent
/// of at least two digits. so `0.1+0.2` reads as "0.3", 10^19 as
/// "10000000000000000000", 10^20 as "1E+20" and 10^-19 as "1E-19".
pub(crate) fn format_number(x: f64) -> String {
    if x == 0.0 || !x.is_finite() {
        return exact_number_text(x);
    }
    let scientific = format!("{:.14e}", x.abs());
    let (mantissa, exponent) = scientific.split_once('e').unwrap_or((&scientific, "0"));
    let exponent: i32 = exponent.parse().unwrap_or(0);
    let digits: String = mantissa.chars().filter(|c| *c != '.').collect();
    let digits = digits.trim_end_matches('0');
    let sign = if x < 0.0 { "-" } else { "" };
    let magnitude = exponent.unsigned_abs() as usize;
    let plain_chars = if exponent < 0 {
        magnitude + 1 + digits.len()
    } else if digits.len() <= magnitude + 1 {
        magnitude + 1
    } else {
        digits.len() + 1
    };
    if plain_chars > PLAIN_TEXT_CHARS {
        let (head, tail) = digits.split_at(1);
        let point = if tail.is_empty() { "" } else { "." };
        let exponent_sign = if exponent < 0 { '-' } else { '+' };
        return format!("{sign}{head}{point}{tail}E{exponent_sign}{magnitude:02}");
    }
    if exponent < 0 {
        let zeros = "0".repeat(magnitude - 1);
        return format!("{sign}0.{zeros}{digits}");
    }
    let whole = magnitude + 1;
    if digits.len() <= whole {
        format!("{sign}{digits:0<whole$}")
    } else {
        format!("{sign}{}.{}", &digits[..whole], &digits[whole..])
    }
}

/// a number as the shortest text that reads back as the same double, for
/// keys and formula text that must not merge distinct values.
pub(crate) fn exact_number_text(n: f64) -> String {
    if n == 0.0 {
        return "0".to_string();
    }
    if n == n.trunc() && n.abs() < 1e15 {
        return format!("{}", n as i64);
    }
    format!("{n}")
}

/// a reference cut to the extent the sheet uses, so a whole-column or
/// whole-row argument costs the authored data rather than a million blanks.
pub(crate) fn bound_area(mut area: Area, ctx: &EvalContext<'_>) -> Area {
    if area.rows >= xlsx_model::MAX_ROWS as usize {
        area.rows = used_height(&area, ctx);
    }
    if area.cols >= xlsx_model::MAX_COLS as usize {
        area.cols = used_width(&area, ctx);
    }
    area
}

pub(crate) fn used_height(area: &Area, ctx: &EvalContext<'_>) -> usize {
    (ctx.provider.used_rows(area.sheet) as usize)
        .saturating_sub(area.start.row as usize)
        .max(1)
}

pub(crate) fn used_width(area: &Area, ctx: &EvalContext<'_>) -> usize {
    (ctx.provider.used_cols(area.sheet) as usize)
        .saturating_sub(area.start.col as usize)
        .max(1)
}

/// a resolved rectangular reference: absolute top-left plus dimensions on a
/// known sheet, for positional access by function modules.
#[derive(Clone, Copy)]
pub(crate) struct Area {
    pub sheet: SheetId,
    pub start: CellRef,
    pub rows: usize,
    pub cols: usize,
}

impl Area {
    /// value at 0-based `(row, col)` within the area.
    pub(crate) fn get(
        &self,
        ctx: &EvalContext<'_>,
        row: usize,
        col: usize,
    ) -> Result<CellValue, ErrorValue> {
        let value = self.get_ref(ctx, row, col)?;
        if !ctx.keep_text(&value) {
            return Err(ErrorValue::Num);
        }
        Ok(value.into_owned())
    }

    /// borrowed variant of `get` for callers that only inspect the value.
    pub(crate) fn get_ref<'p>(
        &self,
        ctx: &EvalContext<'p>,
        row: usize,
        col: usize,
    ) -> Result<Cow<'p, CellValue>, ErrorValue> {
        if !ctx.consume_cells(1) {
            return Err(ErrorValue::Num);
        }
        Ok(self.get_unmetered_ref(ctx, row, col))
    }

    pub(crate) fn get_unmetered_ref<'p>(
        &self,
        ctx: &EvalContext<'p>,
        row: usize,
        col: usize,
    ) -> Cow<'p, CellValue> {
        let cell = CellRef::new(self.start.row + row as u32, self.start.col + col as u32);
        ctx.note_read(self.sheet, cell);
        normalize_cow(ctx.provider.value_cow(self.sheet, cell))
    }

    /// all values in row-major order, borrowed where the provider can lend them.
    pub(crate) fn values_ref<'p>(
        &self,
        ctx: &EvalContext<'p>,
    ) -> Result<Vec<Cow<'p, CellValue>>, ErrorValue> {
        // reading a whole-column or whole-row band for its values costs the
        // extent the sheet reaches; the blanks past it contribute nothing and
        // would spend the recalculation's budget on the address space
        bound_area(*self, ctx).cells_ref(ctx)
    }

    /// every cell of exactly this rectangle, row-major, for an area already
    /// cut to an extent it shares with others.
    pub(crate) fn cells_ref<'p>(
        &self,
        ctx: &EvalContext<'p>,
    ) -> Result<Vec<Cow<'p, CellValue>>, ErrorValue> {
        let count = self.cell_count().ok_or(ErrorValue::Num)?;
        if !ctx.consume_cells(count) {
            return Err(ErrorValue::Num);
        }
        let capacity = usize::try_from(count).map_err(|_| ErrorValue::Num)?;
        let mut out = Vec::with_capacity(capacity);
        for row in 0..self.rows {
            for col in 0..self.cols {
                out.push(self.get_unmetered_ref(ctx, row, col));
            }
        }
        Ok(out)
    }

    /// the cells a read of `read` values left unread past the used extent,
    /// every one of them blank.
    pub(crate) fn unread(&self, read: u64) -> u64 {
        self.cell_count().unwrap_or(0).saturating_sub(read)
    }

    pub(crate) fn cell_count(&self) -> Option<u64> {
        u64::try_from(self.rows)
            .ok()?
            .checked_mul(u64::try_from(self.cols).ok()?)
    }
}

/// the rectangle a reference argument designates, or the error excel reports
/// for it: an unresolved name is #NAME? wherever it appears, not a bad value.
pub(crate) fn required_area(arg: &Expr, ctx: &EvalContext<'_>) -> Result<Area, ErrorValue> {
    match as_area(arg, ctx) {
        Some(area) => Ok(area),
        None => match evaluate(arg, ctx) {
            CellValue::Error { value } => Err(value),
            _ => Err(ErrorValue::Value),
        },
    }
}

/// the areas a `(a,b)` union designates, nested unions flattened in order;
/// `None` when `arg` is not a union.
pub(crate) fn union_areas(
    arg: &Expr,
    ctx: &EvalContext<'_>,
) -> Option<Result<Vec<Area>, ErrorValue>> {
    match arg {
        Expr::FuncCall {
            func: Some(crate::functions::Func::Union),
            args,
            ..
        } => Some(member_areas(args, ctx)),
        _ => None,
    }
}

/// every member of a union must be a reference, all on one sheet.
fn member_areas(members: &[Expr], ctx: &EvalContext<'_>) -> Result<Vec<Area>, ErrorValue> {
    let mut areas = Vec::new();
    for member in members {
        match union_areas(member, ctx) {
            Some(nested) => areas.extend(nested?),
            None => areas.push(required_area(member, ctx)?),
        }
    }
    if areas.iter().any(|area| area.sheet != areas[0].sheet) {
        return Err(ErrorValue::Value);
    }
    Ok(areas)
}

/// interpret an argument as a rectangular reference (1x1 for single cells);
/// `None` for non-references, unknown sheets, and reference functions whose
/// result is #REF!.
pub(crate) fn as_area(arg: &Expr, ctx: &EvalContext<'_>) -> Option<Area> {
    match arg {
        Expr::FuncCall { name, args, .. } if name.eq_ignore_ascii_case("OFFSET") => {
            crate::functions::lookups::offset_area(args, ctx).ok()
        }
        Expr::FuncCall { name, args, .. } if name.eq_ignore_ascii_case("INDIRECT") => {
            crate::functions::lookups::indirect_area(args, ctx).ok()
        }
        Expr::FuncCall { name, args, .. } if name.eq_ignore_ascii_case("INDEX") => {
            crate::functions::lookups::index_area(args, ctx).ok()
        }
        Expr::FuncCall { name, args, .. } if crate::functions::grouping::trims(name) => {
            crate::functions::grouping::trim_area(name, args, ctx).and_then(Result::ok)
        }
        Expr::Ref { sheet, cell } => Some(Area {
            sheet: resolve_sheet(sheet, ctx)?,
            start: *cell,
            rows: 1,
            cols: 1,
        }),
        Expr::Range { sheet, range } => Some(Area {
            sheet: resolve_sheet(sheet, ctx)?,
            start: range.start,
            rows: (range.end.row - range.start.row + 1) as usize,
            cols: (range.end.col - range.start.col + 1) as usize,
        }),
        Expr::ColumnRange { sheet, range } => Some(Area {
            sheet: resolve_sheet(sheet, ctx)?,
            start: CellRef::new(0, range.start),
            rows: xlsx_model::addr::MAX_ROWS as usize,
            cols: (range.end - range.start + 1) as usize,
        }),
        Expr::RowRange { sheet, range } => Some(Area {
            sheet: resolve_sheet(sheet, ctx)?,
            start: CellRef::new(range.start, 0),
            rows: (range.end - range.start + 1) as usize,
            cols: xlsx_model::addr::MAX_COLS as usize,
        }),
        Expr::RangeJoin { start, end } => range_join_area(start, end, ctx).ok(),
        Expr::TableRef { table, spec } => table_area(table, spec, ctx).ok(),
        Expr::Name { scope, name } => {
            if let Some(binding) = bound(scope, name, ctx) {
                return binding.reference().and_then(|expr| as_area(expr, ctx));
            }
            let key = defined_name_key(scope, name, ctx).ok()?;
            let definition = bind_defined_name(key, name, ctx).ok()?;
            ctx.inside_defined_name(&definition, as_area)
        }
        _ => None,
    }
}

/// an argument resolved as a reference once: its rectangle, the error a
/// reference function in it reports, or `None` for a value to compute instead.
/// a caller that keeps the error never evaluates a failed reference again.
pub(crate) fn resolve_area(arg: &Expr, ctx: &EvalContext<'_>) -> Option<Result<Area, ErrorValue>> {
    match arg {
        Expr::FuncCall { name, args, .. } if name.eq_ignore_ascii_case("OFFSET") => {
            Some(crate::functions::lookups::offset_area(args, ctx))
        }
        Expr::FuncCall { name, args, .. } if name.eq_ignore_ascii_case("INDIRECT") => {
            Some(crate::functions::lookups::indirect_area(args, ctx))
        }
        // a computed source is no reference, so the array form indexes it
        Expr::FuncCall { name, args, .. }
            if name.eq_ignore_ascii_case("INDEX") && (2..=3).contains(&args.len()) =>
        {
            let area = resolve_area(&args[0], ctx)?;
            Some(area.and_then(|area| crate::functions::lookups::index_within(area, args, ctx)))
        }
        Expr::FuncCall { name, args, .. } if crate::functions::grouping::trims(name) => {
            crate::functions::grouping::trim_area(name, args, ctx)
        }
        Expr::RangeJoin { start, end } => Some(range_join_area(start, end, ctx)),
        Expr::TableRef { table, spec } => Some(table_area(table, spec, ctx)),
        Expr::Name { scope, name } => {
            if let Some(binding) = bound(scope, name, ctx) {
                return binding.reference().and_then(|expr| resolve_area(expr, ctx));
            }
            let key = defined_name_key(scope, name, ctx).ok()?;
            let definition = bind_defined_name(key, name, ctx).ok()?;
            ctx.inside_defined_name(&definition, resolve_area)
        }
        _ => as_area(arg, ctx).map(Ok),
    }
}

/// the rectangle `start:end` designates, on the sheet both ends share. it
/// reports why an end has no rectangle, so a failed `MATCH` inside
/// `A1:INDEX(..)` surfaces as that end's own error.
pub(crate) fn range_join_area(
    start: &Expr,
    end: &Expr,
    ctx: &EvalContext<'_>,
) -> Result<Area, ErrorValue> {
    let a = endpoint_area(start, ctx)?;
    let b = endpoint_area(end, ctx)?;
    if a.sheet != b.sheet {
        return Err(ErrorValue::Ref);
    }
    let last = |area: &Area| {
        (
            area.start.row.saturating_add(area.rows as u32 - 1),
            area.start.col.saturating_add(area.cols as u32 - 1),
        )
    };
    let (a_bottom, a_right) = last(&a);
    let (b_bottom, b_right) = last(&b);
    let top = a.start.row.min(b.start.row);
    let left = a.start.col.min(b.start.col);
    Ok(Area {
        sheet: a.sheet,
        start: CellRef::new(top, left),
        rows: (a_bottom.max(b_bottom) - top + 1) as usize,
        cols: (a_right.max(b_right) - left + 1) as usize,
    })
}

/// one end of a `:` join. the reference-returning builtins already report
/// their own errors, so those pass straight through.
fn endpoint_area(expr: &Expr, ctx: &EvalContext<'_>) -> Result<Area, ErrorValue> {
    match expr {
        Expr::FuncCall { name, args, .. } if name.eq_ignore_ascii_case("OFFSET") => {
            crate::functions::lookups::offset_area(args, ctx)
        }
        Expr::FuncCall { name, args, .. } if name.eq_ignore_ascii_case("INDEX") => {
            crate::functions::lookups::index_area(args, ctx)
        }
        Expr::FuncCall { name, args, .. } if name.eq_ignore_ascii_case("INDIRECT") => {
            crate::functions::lookups::indirect_area(args, ctx)
        }
        Expr::TableRef { table, spec } => table_area(table, spec, ctx),
        Expr::RangeJoin { start, end } => range_join_area(start, end, ctx),
        Expr::Error(value) => Err(*value),
        _ => as_area(expr, ctx).ok_or(ErrorValue::Ref),
    }
}

/// the rectangle a structured reference designates, on the sheet its table
/// lives on. an unknown table name is #REF!.
pub(crate) fn table_area(
    table: &str,
    spec: &TableSpec,
    ctx: &EvalContext<'_>,
) -> Result<Area, ErrorValue> {
    let definition = ctx.provider.table(table).ok_or(ErrorValue::Ref)?;
    let rect = table_rect(definition, spec, ctx.cell)?;
    Ok(Area {
        sheet: definition.sheet,
        start: rect.start,
        rows: (rect.end.row - rect.start.row + 1) as usize,
        cols: (rect.end.col - rect.start.col + 1) as usize,
    })
}

/// the value a stored cell surfaces as, with invalid stored values mapped to
/// errors.
pub(crate) fn normalize_provider_value(value: CellValue) -> CellValue {
    match provider_error(&value) {
        Some(error) => err(error),
        None => value,
    }
}

/// Map invalid stored values to errors.
fn normalize_cow(value: Cow<'_, CellValue>) -> Cow<'_, CellValue> {
    match provider_error(&value) {
        Some(error) => Cow::Owned(err(error)),
        None => value,
    }
}

/// `ErrorValue` a stored value must surface as, if any.
fn provider_error(value: &CellValue) -> Option<ErrorValue> {
    match value {
        CellValue::Number { value } if !value.is_finite() => Some(ErrorValue::Num),
        CellValue::Text { value }
            if value.len() > MAX_CELL_TEXT_CHARS && value.chars().count() > MAX_CELL_TEXT_CHARS =>
        {
            Some(ErrorValue::Value)
        }
        _ => None,
    }
}

#[cfg(test)]
mod tests {

    /// excel coerces a text time or percentage to a number, so `"0:15"+0` and
    /// `MROUND(x,"0:15")` work on the strings a schedule is written with.
    #[test]
    fn text_coercion_reads_a_clock_and_a_percentage() {
        assert_eq!(parse_num("12"), Some(12.0));
        assert_eq!(parse_num(" 1.5 "), Some(1.5));
        assert_eq!(parse_num("50%"), Some(0.5));
        assert_eq!(parse_num("0:15"), Some(0.25 / 24.0));
        assert_eq!(parse_num("12:00"), Some(0.5));
        assert_eq!(
            parse_num("12:30:45"),
            Some((12.0 * 3600.0 + 30.0 * 60.0 + 45.0) / 86400.0)
        );
        assert_eq!(parse_num("1:30 PM"), Some(13.5 / 24.0));
        assert_eq!(parse_num("12:00 AM"), Some(0.0));
        assert_eq!(parse_num("abc"), None);
        assert_eq!(parse_num("1:60"), None);
        assert_eq!(parse_num("1:2:3:4"), None);
        assert_eq!(parse_num("13:00 PM"), None);
        let huge = format!("{:.0}", f64::MAX);
        assert_eq!(parse_num(&format!("1 {huge}/1")), Some(f64::MAX));
        assert_eq!(parse_num(&format!("1 {huge}0/1")), None);
        assert_eq!(parse_num(&format!("{huge}:00")), None);
    }
    use super::*;
    use crate::parse_formula;
    use xlsx_model::{Cell, DefinedName, Sheet, Workbook};

    #[test]
    fn formula_math_matches_libm_bits() {
        let mut workbook = Workbook::default();
        workbook.sheets.push(Sheet::new("Data"));
        let context = EvalContext::new(&workbook, SheetId(0));
        for (formula, expected) in [
            (
                "=0.6108*EXP(17.27*20/(20+237.3))",
                0.6108 * libm::exp(17.27 * 20.0 / (20.0 + 237.3)),
            ),
            (
                "=(7^1.37)/(15^1.37)",
                libm::pow(7.0, 1.37) / libm::pow(15.0, 1.37),
            ),
            ("=((5/3)^(1/4))-1", libm::pow(5.0 / 3.0, 1.0 / 4.0) - 1.0),
            ("=POWER(7,1.37)", libm::pow(7.0, 1.37)),
            ("=LN(7)", libm::log(7.0)),
            ("=LOG(7,3)", libm::log(7.0) / libm::log(3.0)),
            ("=LOG10(7)", libm::log10(7.0)),
            ("=SIN(1.37)", libm::sin(1.37)),
            ("=COS(1.37)", libm::cos(1.37)),
            ("=TAN(1.37)", libm::tan(1.37)),
            ("=ASIN(0.37)", libm::asin(0.37)),
            ("=ACOS(0.37)", libm::acos(0.37)),
            ("=ATAN(1.37)", libm::atan(1.37)),
            ("=ATAN2(7,3)", libm::atan2(3.0, 7.0)),
            ("=SINH(1.37)", libm::sinh(1.37)),
            ("=COSH(1.37)", libm::cosh(1.37)),
            ("=TANH(1.37)", libm::tanh(1.37)),
        ] {
            let expr = parse_formula(formula.strip_prefix('=').unwrap()).unwrap();
            let CellValue::Number { value } = evaluate(&expr, &context) else {
                panic!("{formula} did not return a number");
            };
            assert_eq!(value.to_bits(), expected.to_bits(), "{formula}");
        }
    }

    fn number(value: f64) -> Cell {
        Cell {
            value: CellValue::Number { value },
            ..Cell::default()
        }
    }

    fn defined_name(name: &str, formula: &str) -> DefinedName {
        DefinedName {
            name: name.into(),
            formula: formula.into(),
            local_sheet: None,
            hidden: false,
        }
    }

    #[test]
    fn indexed_rollback_removes_only_new_name_memos_and_restores_randomness() {
        let mut workbook = Workbook::default();
        workbook.sheets.push(Sheet::new("Data"));
        workbook.defined_names.extend([
            defined_name("Stable", "7"),
            defined_name("Draw", "RAND()"),
            defined_name("Twice", "Draw+Draw"),
        ]);
        let mut context = EvalContext::new(&workbook, SheetId(0));
        context.rand_seed = Some(42);
        let stable = parse_formula("Stable").unwrap();
        let twice = parse_formula("Twice").unwrap();
        assert_eq!(evaluate(&stable, &context), num(7.0));
        let cells = context.remaining_cell_visits.get();
        let names = context.defined_name_values.borrow().insertions.len();
        assert_eq!(names, 1);
        assert!(
            context
                .try_indexed::<()>(|| {
                    assert!(matches!(
                        evaluate(&twice, &context),
                        CellValue::Number { .. }
                    ));
                    assert_eq!(context.defined_name_values.borrow().values.len(), 3);
                    None
                })
                .is_none()
        );
        assert_eq!(context.remaining_cell_visits.get(), cells);
        assert_eq!(context.random_state.get(), None);
        assert_eq!(context.defined_name_values.borrow().values.len(), names);
        assert_eq!(context.defined_name_values.borrow().insertions.len(), names);
        assert_eq!(evaluate(&stable, &context), num(7.0));
        assert_eq!(context.remaining_cell_visits.get(), cells);
        let mut reference = EvalContext::new(&workbook, SheetId(0));
        reference.rand_seed = Some(42);
        assert_eq!(evaluate(&twice, &context), evaluate(&twice, &reference));
        assert!(
            context
                .try_indexed(|| Some(evaluate(&twice, &context)))
                .is_some()
        );
        assert_eq!(context.defined_name_values.borrow().values.len(), 3);
    }

    #[test]
    fn evaluates_workbook_and_sheet_scoped_names() {
        let mut workbook = Workbook::default();
        let mut data = Sheet::new("Data");
        data.set_cell(CellRef::parse_a1("A1").unwrap(), number(7.0));
        let mut other = Sheet::new("Other");
        other.set_cell(CellRef::parse_a1("A1").unwrap(), number(11.0));
        workbook.sheets.extend([data, other]);
        workbook.defined_names.extend([
            DefinedName {
                name: "Input".into(),
                formula: "Data!$A$1".into(),
                local_sheet: None,
                hidden: false,
            },
            DefinedName {
                name: "Input".into(),
                formula: "$A$1".into(),
                local_sheet: Some(SheetId(1)),
                hidden: false,
            },
        ]);

        let workbook_value = parse_formula("Input*2").unwrap();
        assert_eq!(
            evaluate(&workbook_value, &EvalContext::new(&workbook, SheetId(0))),
            CellValue::Number { value: 14.0 }
        );
        assert_eq!(
            evaluate(&workbook_value, &EvalContext::new(&workbook, SheetId(1))),
            CellValue::Number { value: 22.0 }
        );
        let qualified = parse_formula("Data!Input").unwrap();
        assert_eq!(
            evaluate(&qualified, &EvalContext::new(&workbook, SheetId(1))),
            CellValue::Number { value: 7.0 }
        );
    }

    #[test]
    fn unknown_and_recursive_names_return_name_error() {
        let mut workbook = Workbook::default();
        workbook.sheets.push(Sheet::new("Data"));
        workbook.defined_names.push(DefinedName {
            name: "Loop".into(),
            formula: "Loop+1".into(),
            local_sheet: None,
            hidden: false,
        });
        for formula in ["Missing", "Loop"] {
            assert_eq!(
                evaluate(
                    &parse_formula(formula).unwrap(),
                    &EvalContext::new(&workbook, SheetId(0))
                ),
                CellValue::Error {
                    value: ErrorValue::Name
                }
            );
        }
    }

    #[test]
    fn mutually_recursive_names_return_name_error() {
        let mut workbook = Workbook::default();
        workbook.sheets.push(Sheet::new("Data"));
        workbook
            .defined_names
            .extend([defined_name("Ping", "Pong"), defined_name("Pong", "Ping")]);
        let context = EvalContext::new(&workbook, SheetId(0));
        for formula in ["Ping", "Pong"] {
            assert_eq!(
                evaluate(&parse_formula(formula).unwrap(), &context),
                CellValue::Error {
                    value: ErrorValue::Name
                }
            );
        }
    }

    /// `Chain_0=Chain_1+Chain_1`, `Chain_1=Chain_2+Chain_2`, ... doubles the
    /// work per level, so re-expanding a name would cost 2^n.
    #[test]
    fn repeated_defined_name_expansion_stays_linear() {
        const DEPTH: usize = 60;
        let mut workbook = Workbook::default();
        workbook.sheets.push(Sheet::new("Data"));
        for index in 0..DEPTH {
            let next = index + 1;
            workbook.defined_names.push(defined_name(
                &format!("Chain_{index}"),
                &format!("Chain_{next}+Chain_{next}"),
            ));
        }
        workbook
            .defined_names
            .push(defined_name(&format!("Chain_{DEPTH}"), "1"));

        DEFINED_NAME_EXPANSIONS.with(|count| count.set(0));
        let value = evaluate(
            &parse_formula("Chain_0").unwrap(),
            &EvalContext::new(&workbook, SheetId(0)),
        );
        let expansions = DEFINED_NAME_EXPANSIONS.with(std::cell::Cell::get);

        assert_eq!(
            value,
            CellValue::Number {
                value: 2f64.powi(DEPTH as i32)
            }
        );
        assert_eq!(expansions, DEPTH + 1);
    }

    #[test]
    fn a_context_without_a_parse_cache_parses_each_definition_once() {
        let mut workbook = Workbook::default();
        let mut data = Sheet::new("Data");
        for (at, value) in [("A1", 1.0), ("A2", 2.0), ("A3", 3.0)] {
            data.set_cell(CellRef::parse_a1(at).unwrap(), number(value));
        }
        workbook.sheets.extend([data, Sheet::new("Other")]);
        workbook.defined_names.extend([
            defined_name("Inner", "Data!$A$1:$A$3"),
            defined_name("Outer", "Inner"),
        ]);
        let context = EvalContext::new(&workbook, SheetId(0));
        let other = context.for_sheet(SheetId(1));
        let rows = parse_formula("ROWS(Outer)").unwrap();
        let total = parse_formula("SUM(Outer)+SUM(Inner)").unwrap();

        DEFINED_NAME_PARSES.with(|count| count.set(0));
        for _ in 0..8 {
            assert_eq!(evaluate(&rows, &other), num(3.0));
            assert_eq!(evaluate(&rows, &context), num(3.0));
            assert_eq!(evaluate(&total, &context), num(12.0));
        }
        let parses = DEFINED_NAME_PARSES.with(std::cell::Cell::get);

        assert_eq!(parses, 2);
    }

    #[test]
    fn a_restarted_context_keeps_its_parsed_definitions() {
        let mut workbook = Workbook::default();
        let mut data = Sheet::new("Data");
        data.set_cell(CellRef::parse_a1("A1").unwrap(), number(1.0));
        workbook.sheets.push(data);
        workbook.defined_names.extend([
            defined_name("Kind", "IF(Data!$A$1=1,\"S\",\"T\")"),
            defined_name("Code", "Data!$A$1+301"),
        ]);
        let context = EvalContext::new(&workbook, SheetId(0));
        let kind = parse_formula("OR(Kind=\"S\",Kind=\"M\")").unwrap();
        let code = parse_formula("OR(Code=302,Code=303)").unwrap();
        let fresh = |formula: &Expr| evaluate(formula, &EvalContext::new(&workbook, SheetId(0)));
        let expected = [fresh(&kind), fresh(&code)];
        assert_eq!(expected, [boolean(true), boolean(true)]);

        DEFINED_NAME_PARSES.with(|count| count.set(0));
        for _ in 0..8 {
            context.restart();
            assert_eq!(evaluate(&kind, &context), expected[0]);
            context.restart();
            assert_eq!(evaluate(&code, &context), expected[1]);
        }
        let parses = DEFINED_NAME_PARSES.with(std::cell::Cell::get);

        assert_eq!(parses, 2);
    }

    fn names_workbook() -> Workbook {
        let mut workbook = Workbook::default();
        let mut data = Sheet::new("Data");
        for (at, value) in [("A1", 1.0), ("A2", 2.0), ("A3", 3.0), ("B1", 2.0)] {
            data.set_cell(CellRef::parse_a1(at).unwrap(), number(value));
        }
        workbook.sheets.extend([data, Sheet::new("Other")]);
        workbook.defined_names.extend([
            defined_name("Block", "Data!$A$1:$A$3"),
            defined_name("Rate", "0.25"),
            defined_name(
                "Pick",
                "IF(Data!$B$1>1,SWITCH(Data!$B$1,2,\"two\",3,\"three\",\"many\"),\"few\")",
            ),
            defined_name("Input", "Data!$A$1"),
            DefinedName {
                name: "Input".into(),
                formula: "Data!$A$2".into(),
                local_sheet: Some(SheetId(1)),
                hidden: false,
            },
            defined_name("Loop", "Loop+1"),
            defined_name("Broken", "[1]Sheet1!$A$1"),
            defined_name("Garbled", "SUM(1,"),
        ]);
        for index in 0..MAX_DEFINED_NAME_DEPTH + 4 {
            let next = index + 1;
            workbook.defined_names.push(defined_name(
                &format!("Deep_{index}"),
                &format!("Deep_{next}"),
            ));
        }
        workbook.defined_names.push(defined_name(
            &format!("Deep_{}", MAX_DEFINED_NAME_DEPTH + 4),
            "7",
        ));
        workbook
    }

    /// a value, the engine gaps its evaluation added, and whether the context
    /// has read another workbook.
    fn observed(formula: &Expr, context: &EvalContext<'_>) -> (CellValue, u64, bool) {
        let gaps = context.unsupported_checkpoint();
        let value = evaluate(formula, context);
        let added = context.unsupported_checkpoint() - gaps;
        (value, added, context.read_other_workbook())
    }

    #[test]
    fn one_context_answers_name_formulas_as_fresh_contexts_do() {
        let workbook = names_workbook();
        let sources = [
            "SUM(Block)",
            "ROWS(Block)+Rate*4",
            "Rate*2",
            "Pick",
            "Input",
            "Other!Input+Input",
            "Loop",
            "Deep_0",
            "Broken",
            "IFERROR(Broken,0)",
            "Garbled",
        ];
        let formulas: Vec<Expr> = sources
            .iter()
            .map(|source| parse_formula(source).unwrap())
            .collect();
        let fresh: Vec<_> = formulas
            .iter()
            .map(|formula| observed(formula, &EvalContext::new(&workbook, SheetId(0))))
            .collect();
        for (source, (_, _, other)) in sources.iter().zip(&fresh) {
            assert_eq!(*other, source.contains("Broken"), "{source}");
        }
        assert_eq!(fresh[8], (err(ErrorValue::Name), 1, true));
        assert_eq!(fresh[6].0, err(ErrorValue::Name));
        assert_eq!(fresh[7].0, err(ErrorValue::Num));

        let shared = EvalContext::new(&workbook, SheetId(0));
        for _ in 0..2 {
            for (index, formula) in formulas.iter().enumerate() {
                let (source, (value, gaps, _)) = (sources[index], &fresh[index]);
                let (again, added, _) = observed(formula, &shared);
                assert_eq!(&again, value, "{source}");
                assert_eq!(added, *gaps, "{source}");
            }
        }
        assert!(shared.read_other_workbook());

        let broken = EvalContext::new(&workbook, SheetId(0));
        for _ in 0..3 {
            assert_eq!(
                observed(&formulas[8], &broken),
                (err(ErrorValue::Name), 1, true)
            );
        }

        let local = parse_formula("Input*10+SUM(Block)").unwrap();
        assert_eq!(
            evaluate(&local, &shared.for_sheet(SheetId(1))),
            evaluate(&local, &EvalContext::new(&workbook, SheetId(1)))
        );
        assert_eq!(evaluate(&local, &shared.for_sheet(SheetId(1))), num(26.0));
    }

    #[test]
    fn a_redefined_name_reads_its_new_definition_in_a_new_context() {
        let mut workbook = Workbook::default();
        let mut data = Sheet::new("Data");
        data.set_cell(CellRef::parse_a1("A1").unwrap(), number(5.0));
        data.set_cell(CellRef::parse_a1("A2").unwrap(), number(9.0));
        workbook.sheets.push(data);
        workbook
            .defined_names
            .push(defined_name("Input", "Data!$A$1"));
        let formula = parse_formula("Input*2+ROWS(Input)").unwrap();

        let before = EvalContext::new(&workbook, SheetId(0));
        assert_eq!(evaluate(&formula, &before), num(11.0));
        assert_eq!(evaluate(&formula, &before), num(11.0));

        workbook.defined_names[0].formula = "Data!$A$2".into();
        let after = EvalContext::new(&workbook, SheetId(0));
        assert_eq!(evaluate(&formula, &after), num(19.0));
        assert_eq!(evaluate(&formula, &after), num(19.0));
    }

    #[test]
    fn let_bound_names_join_to_qualified_cells() {
        let mut workbook = Workbook::default();
        for name in ["Data", "Data Set"] {
            let mut sheet = Sheet::new(name);
            sheet.set_cell(CellRef::new(0, 0), number(2.0));
            sheet.set_cell(CellRef::new(1, 0), number(3.0));
            workbook.sheets.push(sheet);
        }
        let context = EvalContext::new(&workbook, SheetId(0));
        for sheet in ["Data", "'Data Set'"] {
            let source = format!("_xlfn.LET(_xlpm.c,{sheet}!A1,SUM(_xlpm.c:{sheet}!A2))");
            assert_eq!(
                evaluate(&parse_formula(&source).unwrap(), &context),
                num(5.0)
            );
        }
    }

    #[test]
    fn sheet_names_with_r1c1_prefixes_remain_qualified_references() {
        let mut workbook = Workbook::default();
        let mut sheet = Sheet::new("RCost");
        sheet.set_cell(CellRef::new(0, 0), number(7.0));
        workbook.sheets.push(sheet);
        let context = EvalContext::new(&workbook, SheetId(0));
        for source in ["RCost!A1", r#"INDIRECT("RCost!R1C1",FALSE)"#] {
            assert_eq!(
                evaluate(&parse_formula(source).unwrap(), &context),
                num(7.0),
            );
        }
        for (source, printed) in [
            ("R2C3x!A1", "'R2C3x'!A1"),
            ("RCPT!A1:B5", "'RCPT'!A1:B5"),
            ("RC_Data!Total", "'RC_Data'!Total"),
            ("RC!A1", "'RC'!A1"),
            ("R2C3!A1", "'R2C3'!A1"),
        ] {
            let ast = parse_formula(source).unwrap();
            assert_eq!(ast.to_formula(), printed);
            assert_eq!(parse_formula(printed).unwrap(), ast);
        }
        assert!(crate::parser::is_formula_source("[1]RCost!A1"));
        assert!(parse_formula("_xlpm.c:RCost!A2").is_ok());
    }

    #[test]
    fn direct_evaluation_keeps_quoted_external_reference_errors_and_lazy_branches() {
        let mut workbook = Workbook::default();
        workbook.sheets.push(Sheet::new("Data"));
        workbook
            .defined_names
            .push(defined_name("Rates", "'[Book.xlsx]Data'!$A$1"));
        let context = EvalContext::new(&workbook, SheetId(0));
        for (source, expected) in [
            ("IF(TRUE,42,'[1]Data'!A1)", num(42.0)),
            ("'[1]Data'!#REF!", err(ErrorValue::Ref)),
            ("'[x]Data'!A1", err(ErrorValue::Ref)),
            ("Rates", err(ErrorValue::Ref)),
        ] {
            assert_eq!(
                evaluate(&parse_formula(source).unwrap(), &context),
                expected,
                "{source}"
            );
        }
    }

    #[test]
    fn workbook_path_qualifiers_cannot_resolve_to_a_local_sheet() {
        let scope = r"C:\Books\Data.xlsx";
        let mut workbook = Workbook::default();
        let mut sheet = Sheet::new(scope);
        sheet.set_cell(CellRef::new(0, 0), number(7.0));
        workbook.sheets.push(sheet);
        workbook
            .defined_names
            .push(defined_name("PathTarget", &format!("'{scope}'!A1")));
        assert_eq!(workbook.sheet_id(scope), Some(SheetId(0)));

        let context = EvalContext::new(&workbook, SheetId(0));
        assert_eq!(evaluate(&parse_formula("A1").unwrap(), &context), num(7.0));
        for (source, expected) in [
            (format!(r#"INDIRECT("'{scope}'!A1")"#), ErrorValue::Ref),
            (
                format!(r#"INDIRECT("'{scope}'!R1C1",FALSE)"#),
                ErrorValue::Ref,
            ),
            ("PathTarget".into(), ErrorValue::Ref),
        ] {
            assert_eq!(
                evaluate(&parse_formula(&source).unwrap(), &context),
                err(expected),
                "{source}"
            );
        }
    }

    #[test]
    fn deep_acyclic_name_chains_resolve_to_the_terminal_value() {
        let mut workbook = Workbook::default();
        workbook.sheets.push(Sheet::new("Data"));
        for index in 0..MAX_DEFINED_NAME_DEPTH - 1 {
            let next = index + 1;
            workbook.defined_names.push(defined_name(
                &format!("Link_{index}"),
                &format!("Link_{next}"),
            ));
        }
        workbook.defined_names.push(defined_name(
            &format!("Link_{}", MAX_DEFINED_NAME_DEPTH - 1),
            "7",
        ));

        assert_eq!(
            evaluate(
                &parse_formula("Link_0").unwrap(),
                &EvalContext::new(&workbook, SheetId(0)),
            ),
            CellValue::Number { value: 7.0 }
        );
    }

    #[test]
    fn name_chains_past_the_depth_limit_report_a_number_error() {
        let mut workbook = Workbook::default();
        workbook.sheets.push(Sheet::new("Data"));
        for index in 0..MAX_DEFINED_NAME_DEPTH + 4 {
            let next = index + 1;
            workbook.defined_names.push(defined_name(
                &format!("Link_{index}"),
                &format!("Link_{next}"),
            ));
        }
        workbook.defined_names.push(defined_name(
            &format!("Link_{}", MAX_DEFINED_NAME_DEPTH + 4),
            "7",
        ));

        assert_eq!(
            evaluate(
                &parse_formula("Link_0").unwrap(),
                &EvalContext::new(&workbook, SheetId(0)),
            ),
            err(ErrorValue::Num)
        );
    }

    #[test]
    fn defined_name_expansion_charges_the_work_budget() {
        let mut workbook = Workbook::default();
        workbook.sheets.push(Sheet::new("Data"));
        for index in 0..4 {
            workbook.defined_names.push(defined_name(
                &format!("Step_{index}"),
                &format!("Step_{}", index + 1),
            ));
        }
        workbook.defined_names.push(defined_name("Step_4", "1"));

        let context =
            EvalContext::with_budget(&workbook, SheetId(0), Rc::new(EvaluationBudget::new(2)));
        assert_eq!(
            evaluate(&parse_formula("Step_0").unwrap(), &context),
            CellValue::Error {
                value: ErrorValue::Num
            }
        );
        assert!(context.exhausted());
    }

    fn charged(formula: &str, workbook: &Workbook) -> (CellValue, u64) {
        let context = EvalContext::new(workbook, SheetId(0));
        let value = evaluate(&parse_formula(formula).unwrap(), &context);
        let spent = MAX_EVALUATION_CELL_VISITS - context.remaining_cell_visits.get();
        (value, spent)
    }

    /// `XLOOKUP` resolves each reference argument once, so an `OFFSET` whose
    /// height sums a long column costs that column one read, and `IFERROR`
    /// keeps the answer under a budget one read fits in.
    #[test]
    fn xlookup_resolves_each_reference_once() {
        let mut workbook = Workbook::default();
        let mut sheet = Sheet::new("Data");
        sheet.set_cell(CellRef::new(599_999, 0), number(1.0));
        sheet.set_cell(CellRef::new(0, 2), number(1.0));
        sheet.set_cell(CellRef::new(0, 3), number(42.0));
        workbook.sheets.push(sheet);
        let answer = CellValue::Number { value: 42.0 };
        let (_, column) = charged("SUM(A:A)", &workbook);
        let (value, plain) = charged("_xlfn.XLOOKUP(1,C1,D1)", &workbook);
        assert_eq!(value, answer);
        assert!(plain <= 2, "{plain}");
        let (value, offset) = charged("_xlfn.XLOOKUP(1,OFFSET(C1,0,0,SUM(A:A)),D1)", &workbook);
        assert_eq!(value, answer);
        assert!(offset <= column + plain, "{offset} > {column} + {plain}");
        let guarded = "IFERROR(_xlfn.XLOOKUP(1,OFFSET(C1,0,0,SUM(A:A)),D1),0)";
        assert_eq!(charged(guarded, &workbook).0, answer);
    }

    #[test]
    fn xlookup_short_circuits_an_error_key_before_resolving_references() {
        let mut workbook = Workbook::default();
        let mut sheet = Sheet::new("Data");
        sheet.set_cell(CellRef::new(599_999, 0), number(1.0));
        sheet.set_cell(CellRef::new(0, 2), number(1.0));
        sheet.set_cell(CellRef::new(0, 3), number(42.0));
        workbook.sheets.push(sheet);
        let formula = "IFERROR(IFERROR(XLOOKUP(NA(),OFFSET(C1,0,0,SUM(A:A)),D1),42)+SUM(A:A),0)";
        assert_eq!(
            charged(formula, &workbook).0,
            CellValue::Number { value: 43.0 }
        );
    }

    #[test]
    fn xlookup_short_circuits_an_error_lookup_before_resolving_the_result() {
        let mut workbook = Workbook::default();
        let mut sheet = Sheet::new("Data");
        sheet.set_cell(CellRef::new(599_999, 0), number(1.0));
        sheet.set_cell(CellRef::new(0, 3), number(42.0));
        workbook.sheets.push(sheet);
        let formula = "IFERROR(IFERROR(XLOOKUP(1,NA(),OFFSET(D1,0,0,SUM(A:A))),42)+SUM(A:A),0)";
        assert_eq!(
            charged(formula, &workbook).0,
            CellValue::Number { value: 43.0 }
        );
    }

    #[test]
    fn xlookup_reuses_the_key_when_delegating_to_arrays() {
        let mut workbook = Workbook::default();
        let mut sheet = Sheet::new("Data");
        sheet.set_cell(CellRef::new(599_999, 0), number(1.0));
        workbook.sheets.push(sheet);
        let formula = "IFERROR(XLOOKUP(SUM(A:A),{1},{42},SUM(A:A)),0)";
        assert_eq!(
            charged(formula, &workbook).0,
            CellValue::Number { value: 42.0 }
        );
    }

    #[test]
    fn xlookup_resolves_a_failed_reference_once() {
        let mut workbook = Workbook::default();
        let mut sheet = Sheet::new("Data");
        sheet.set_cell(CellRef::new(299_999, 0), number(1.0));
        sheet.set_cell(CellRef::new(0, 2), number(1.0));
        sheet.set_cell(CellRef::new(0, 3), number(42.0));
        workbook.sheets.push(sheet);
        workbook
            .defined_names
            .push(defined_name("rng", "OFFSET(C1,0,0,0*SUM(A:A))"));
        let (_, column) = charged("SUM(A:A)", &workbook);
        let wrong: Vec<_> = [
            (
                "IFERROR(XLOOKUP(1,OFFSET(C1,0,0,0*SUM(A:A)),D1),SUM(A:A))",
                1.0,
            ),
            (
                "IFERROR(XLOOKUP(1,INDEX(OFFSET(C1,0,0,SUM(A:A)),2),D1),SUM(A:A))",
                1.0,
            ),
            ("IFERROR(XLOOKUP(1,rng,D1),SUM(A:A))", 1.0),
            (
                "IFERROR(XLOOKUP(1,{1},OFFSET(D1,0,0,0*SUM(A:A))),SUM(A:A))",
                1.0,
            ),
            (
                "IFERROR(XLOOKUP(1,{1},INDEX(OFFSET(D1,0,0,SUM(A:A)),2)),SUM(A:A))",
                1.0,
            ),
            ("IFERROR(XLOOKUP(1,{1},rng),SUM(A:A))", 1.0),
            ("XLOOKUP(1,{1},INDEX(OFFSET(D1,0,0,SUM(A:A)),1))", 42.0),
            (
                "IFERROR(XLOOKUP(1,C1,+OFFSET(D1,0,0,0*SUM(A:A))),SUM(A:A))",
                1.0,
            ),
            ("IFERROR(XLOOKUP(1,C1,+rng),SUM(A:A))", 1.0),
        ]
        .into_iter()
        .map(|(formula, answer)| (formula, answer, charged(formula, &workbook)))
        .filter(|(_, answer, (value, spent))| {
            *value != CellValue::Number { value: *answer } || *spent > 2 * column + 2
        })
        .collect();
        assert!(wrong.is_empty(), "{column} per column: {wrong:?}");
    }

    /// a result argument that fails answers before the lookup reference is
    /// read, as excel takes the arguments in order.
    #[test]
    fn xlookup_reports_a_failed_result_before_reading_the_lookup() {
        let mut workbook = Workbook::default();
        let mut sheet = Sheet::new("Data");
        sheet.set_cell(CellRef::new(599_999, 0), number(1.0));
        workbook.sheets.push(sheet);
        let refused = || CellValue::Error {
            value: ErrorValue::Ref,
        };
        let name = || CellValue::Error {
            value: ErrorValue::Name,
        };
        let value = || CellValue::Error {
            value: ErrorValue::Value,
        };
        let one = || CellValue::Number { value: 1.0 };
        let wrong: Vec<_> = [
            ("XLOOKUP(1,A1:B600000,OFFSET(D1,0,0,0))", refused()),
            ("IFERROR(XLOOKUP(1,A:A,OFFSET(D1,0,0,0)),SUM(A:A))", one()),
            ("XLOOKUP(1,A1:B600000,unknown_name)", name()),
            ("IFERROR(XLOOKUP(1,A:A,unknown_name),SUM(A:A))", one()),
            ("XLOOKUP(1,A1:B600000,Missing!D1)", refused()),
            ("IFERROR(XLOOKUP(1,A:A,Missing!D1),SUM(A:A))", one()),
            ("XLOOKUP(1,A1:B600000,#REF!)", refused()),
            ("IFERROR(XLOOKUP(1,A:A,NA()),SUM(A:A))", one()),
            ("XLOOKUP(1,A1:B600000,42)", value()),
            ("XLOOKUP(1,{1;2},A1:B600000)", value()),
            ("IFERROR(XLOOKUP(1,A:A,42),SUM(A:A))", one()),
            ("IFERROR(XLOOKUP(1,{1;2},A:A),SUM(A:A))", one()),
            ("IFERROR(XLOOKUP(0,42,A:A),SUM(A:A))", one()),
        ]
        .into_iter()
        .map(|(formula, answer)| (formula, charged(formula, &workbook).0, answer))
        .filter(|(_, value, answer)| value != answer)
        .collect();
        assert!(wrong.is_empty(), "{wrong:?}");
    }

    /// a whole column stands for its used rows only beside a block computed
    /// over as many rows, so otherwise it is checked as written.
    #[test]
    fn xlookup_checks_a_whole_column_beside_one_cell_as_written() {
        let mut workbook = Workbook::default();
        let mut sheet = Sheet::new("Data");
        sheet.set_cell(CellRef::new(0, 0), number(1.0));
        workbook.sheets.push(sheet);
        let refused = CellValue::Error {
            value: ErrorValue::Value,
        };
        let formulas = [
            "XLOOKUP(0,A:A,42)",
            "XLOOKUP(1,A:A,42)",
            "XLOOKUP(1,A:A,{10;20})",
        ];
        for formula in formulas {
            assert_eq!(charged(formula, &workbook).0, refused, "{formula}");
        }
    }

    #[test]
    fn rejects_ranges_over_the_evaluation_budget() {
        let mut workbook = Workbook::default();
        workbook.sheets.push(Sheet::new("Data"));
        workbook.sheets.push(Sheet::new("Formula"));
        // a cell in the far corner gives Data the extent the guard is for
        workbook.sheet_mut(SheetId(0)).unwrap().set_cell(
            CellRef::parse_a1("XFD1048576").unwrap(),
            xlsx_model::Cell {
                value: CellValue::Number { value: 1.0 },
                ..xlsx_model::Cell::default()
            },
        );
        let expression = parse_formula("SUM(Data!A1:XFD1048576)").unwrap();
        let context = EvalContext::new(&workbook, SheetId(1));
        assert_eq!(
            evaluate(&expression, &context),
            CellValue::Error {
                value: ErrorValue::Num
            }
        );
        assert!(context.exhausted());
    }

    #[test]
    fn evaluates_large_ranges_within_the_cumulative_budget() {
        let mut workbook = Workbook::default();
        workbook.sheets.push(Sheet::new("Data"));
        workbook.sheets.push(Sheet::new("Formula"));
        let expression = parse_formula("SUM(Data!A1:A100001)").unwrap();
        let context = EvalContext::new(&workbook, SheetId(1));
        assert_eq!(
            evaluate(&expression, &context),
            CellValue::Number { value: 0.0 }
        );
        assert!(!context.exhausted());
    }

    #[test]
    fn metadata_functions_do_not_consume_the_referenced_area() {
        let mut workbook = Workbook::default();
        workbook.sheets.push(Sheet::new("Data"));
        let expression = parse_formula("ROWS(A1:XFD1048576)").unwrap();
        let context = EvalContext::new(&workbook, SheetId(0));
        assert_eq!(
            evaluate(&expression, &context),
            CellValue::Number { value: 1_048_576.0 }
        );
        assert!(!context.exhausted());
    }

    #[test]
    fn shared_budget_applies_across_contexts() {
        let mut workbook = Workbook::default();
        workbook.sheets.push(Sheet::new("Data"));
        let budget = Rc::new(EvaluationBudget::new(1));
        let first = EvalContext::with_budget(&workbook, SheetId(0), Rc::clone(&budget));
        let second = EvalContext::with_budget(&workbook, SheetId(0), budget);
        let expression = parse_formula("A1").unwrap();
        assert_eq!(evaluate(&expression, &first), CellValue::Empty);
        assert_eq!(
            evaluate(&expression, &second),
            CellValue::Error {
                value: ErrorValue::Num
            }
        );
        assert!(second.exhausted());
    }

    #[test]
    fn criteria_short_circuit_charges_only_actual_reads() {
        let mut workbook = Workbook::default();
        workbook.sheets.push(Sheet::new("Data"));
        let expression = parse_formula("COUNTIFS(A1:A600000,\"x\",B1:B600000,\"y\")").unwrap();
        let context = EvalContext::new(&workbook, SheetId(0));
        assert_eq!(
            evaluate(&expression, &context),
            CellValue::Number { value: 0.0 }
        );
        assert!(!context.exhausted());
    }

    #[test]
    fn exact_lookup_over_an_empty_column_stays_in_budget() {
        let mut workbook = Workbook::default();
        workbook.sheets.push(Sheet::new("Data"));
        let na = CellValue::Error {
            value: ErrorValue::NA,
        };
        let expression = parse_formula("VLOOKUP(0,A1:B1048576,2,FALSE)").unwrap();
        let context = EvalContext::new(&workbook, SheetId(0));
        assert_eq!(evaluate(&expression, &context), na);
        assert!(!context.exhausted());

        let expression = parse_formula("XLOOKUP(0,A1:A1048576,B1:B1048576)").unwrap();
        let context = EvalContext::new(&workbook, SheetId(0));
        assert_eq!(evaluate(&expression, &context), na);
        assert!(!context.exhausted());

        // misses over whole columns read only the used rows, so two of them fit
        let expression = parse_formula("IFNA(XLOOKUP(0,A:A,B:B),XLOOKUP(1,A:A,B:B))").unwrap();
        let context = EvalContext::new(&workbook, SheetId(0));
        assert_eq!(evaluate(&expression, &context), na);
        assert!(!context.exhausted());
    }

    fn array_answers(workbook: &Workbook, formulas: &[(&str, CellValue)]) -> Vec<String> {
        formulas
            .iter()
            .filter_map(|(formula, answer)| {
                let context = EvalContext::new(workbook, SheetId(0));
                let expression = parse_formula(formula).unwrap();
                let value = crate::array::evaluate_array(&expression, &context);
                let value = value.into_scalar();
                let exhausted = context.exhausted();
                (value != *answer || exhausted)
                    .then(|| format!("{formula}: {value:?}, exhausted {exhausted}"))
            })
            .collect()
    }

    #[test]
    fn array_exact_lookup_resolves_its_reference_once() {
        let mut workbook = Workbook::default();
        let mut sheet = Sheet::new("Data");
        sheet.set_cell(CellRef::new(0, 0), number(1.0));
        sheet.set_cell(CellRef::new(0, 1), number(42.0));
        sheet.set_cell(CellRef::new(599_999, 2), number(0.0));
        workbook.sheets.push(sheet);
        workbook
            .defined_names
            .push(defined_name("rng", "OFFSET(A1,0,0,1+SUM(C1:C600000))"));
        let found = CellValue::Number { value: 42.0 };
        let first = CellValue::Number { value: 1.0 };
        // an array formula takes the array forms of both lookups
        let wrong = array_answers(
            &workbook,
            &[
                (
                    "XLOOKUP({1},OFFSET(A1,0,0,1+SUM(C1:C600000)),B1)",
                    found.clone(),
                ),
                ("XMATCH({1},OFFSET(A1,0,0,1+SUM(C1:C600000)))", first),
                ("XLOOKUP({1},rng,B1)", found.clone()),
                (
                    "XLOOKUP({1},INDEX(A1:A2,1+SUM(C1:C600000)+(A1:A2=0)),B1)",
                    found,
                ),
            ],
        );
        assert!(wrong.is_empty(), "{wrong:#?}");
    }

    #[test]
    fn array_exact_lookup_keeps_both_forms_of_index() {
        let text = |value: &str| Cell {
            value: CellValue::Text {
                value: value.into(),
            },
            ..Cell::default()
        };
        let second = CellValue::Number { value: 2.0 };
        let mut workbook = Workbook::default();
        let mut sheet = Sheet::new("Data");
        let fruit = ["  pear ", "apple", "pear", "apple"];
        for (row, value) in fruit.into_iter().enumerate() {
            sheet.set_cell(CellRef::new(row as u32, 0), text(value));
        }
        workbook.sheets.push(sheet);
        let mut wrong = array_answers(
            &workbook,
            &[
                (
                    "_xlfn.LET(_xlpm.d,A1:A4,_xlfn.XMATCH(\"pear\",INDEX(_xlpm.d,{2;3})))",
                    second.clone(),
                ),
                (
                    "_xlfn.LET(_xlpm.d,A1:A4,_xlfn.XLOOKUP(\"pear\",INDEX(_xlpm.d,{2;3}),{10;20}))",
                    CellValue::Number { value: 20.0 },
                ),
            ],
        );
        let mut workbook = Workbook::default();
        let mut sheet = Sheet::new("Data");
        sheet.set_cell(CellRef::new(0, 0), number(10.0));
        sheet.set_cell(CellRef::new(0, 1), number(20.0));
        sheet.set_cell(CellRef::new(0, 2), number(1.0));
        sheet.set_cell(CellRef::new(1, 2), number(2.0));
        workbook.sheets.push(sheet);
        let more = array_answers(&workbook, &[("XMATCH(20,INDEX(A1:B2,C1:C2,0))", second)]);
        wrong.extend(more);
        assert!(wrong.is_empty(), "{wrong:#?}");
    }

    #[test]
    fn non_finite_arithmetic_becomes_num_error() {
        let mut workbook = Workbook::default();
        workbook.sheets.push(Sheet::new("Data"));
        for formula in ["MEDIAN(1e307*1e307,1)", "SMALL(1e307*1e307,1)"] {
            let expression = parse_formula(formula).unwrap();
            let context = EvalContext::new(&workbook, SheetId(0));
            assert_eq!(
                evaluate(&expression, &context),
                CellValue::Error {
                    value: ErrorValue::Num
                }
            );
        }
    }

    #[test]
    fn generated_text_respects_the_excel_cell_limit() {
        let mut workbook = Workbook::default();
        workbook.sheets.push(Sheet::new("Data"));
        for formula in [
            "REPT(\"xx\",1e20)",
            "TEXTJOIN(REPT(\"x\",32767),FALSE,\"a\",\"b\")",
            "CONCAT(REPT(\"x\",20000),REPT(\"y\",20000))",
            "REPT(\"x\",32767)&\"x\"",
        ] {
            let expression = parse_formula(formula).unwrap();
            let context = EvalContext::new(&workbook, SheetId(0));
            assert_eq!(
                evaluate(&expression, &context),
                CellValue::Error {
                    value: ErrorValue::Value
                }
            );
        }
    }

    fn lambda_calls(formula: &str) -> (CellValue, usize) {
        let mut workbook = Workbook::default();
        workbook.sheets.push(Sheet::new("Data"));
        LAMBDA_CALLS.with(|count| count.set(0));
        let context = EvalContext::new(&workbook, SheetId(0));
        let value = evaluate(&parse_formula(formula).unwrap(), &context);
        (value, LAMBDA_CALLS.with(|count| count.get()))
    }

    /// a callback whose body the budget refuses stops at that refusal instead
    /// of running the refused work once per remaining element.
    #[test]
    fn a_callback_stops_once_the_budget_is_spent() {
        let (value, calls) = lambda_calls(
            "SUM(_xlfn.MAKEARRAY(50,1,_xlfn.LAMBDA(_xlpm.rr,_xlpm.cc,SUM(_xlfn.SEQUENCE(1000000)))))",
        );
        assert_eq!(value, err(ErrorValue::Num));
        assert!(calls <= 2, "{calls} calls");
    }

    /// each call of a callback pays for the body it evaluates, so a long body
    /// cannot run once per cell of a large block on one cell's budget.
    #[test]
    fn a_long_callback_body_pays_for_every_call() {
        let body = vec!["_xlpm.r"; 1000].join(",");
        let (value, calls) = lambda_calls(&format!(
            "SUM(_xlfn.MAKEARRAY(2000,1,_xlfn.LAMBDA(_xlpm.r,_xlpm.c,SUM({body}))))"
        ));
        assert_eq!(value, err(ErrorValue::Num));
        assert!(calls < 2000, "{calls} calls");
    }

    /// `XLOOKUP` evaluates its fallback once however many keys miss.
    #[test]
    fn xlookup_evaluates_its_fallback_once() {
        let (value, calls) = lambda_calls(
            "SUM(_xlfn.XLOOKUP(_xlfn.SEQUENCE(100),A1:A2,A1:A2,_xlfn.REDUCE(1,{1},_xlfn.LAMBDA(_xlpm.a,_xlpm.v,_xlpm.a))))",
        );
        assert_eq!(value, num(100.0));
        assert_eq!(calls, 1);
    }

    /// work that outgrows the cells it reads is charged before it is done:
    /// broadcasting, a block of keys against a block, a matrix product, and
    /// an argument evaluated again for every lifted element.
    #[test]
    fn superlinear_array_work_is_charged() {
        let ones = vec!["1"; 2000].join(",");
        let lifted = vec!["FALSE,0"; 1000].join(",");
        for formula in [
            "SUMPRODUCT(_xlfn.SEQUENCE(2000),_xlfn.SEQUENCE(1,2000))".to_string(),
            format!("SUMPRODUCT(_xlfn.SEQUENCE(1000000),{ones})"),
            "SUM(MATCH(_xlfn.SEQUENCE(2000),_xlfn.SEQUENCE(2000,1,-1),0))".to_string(),
            "SUM(_xlfn.XMATCH(_xlfn.SEQUENCE(2000),_xlfn.SEQUENCE(2000,1,-1)))".to_string(),
            "SUM(MMULT(_xlfn.SEQUENCE(200,500),_xlfn.SEQUENCE(500,200)))".to_string(),
            format!("SUM(MATCH(_xlfn.SEQUENCE(1000),A1,SUM({ones})))"),
            format!("SUM(_xlfn.IFS(_xlfn.SEQUENCE(1000)<0,0,{lifted},TRUE,1))"),
            "ROWS(_xlfn.TEXTSPLIT(REPT(\"a\",30000),_xlfn.SEQUENCE(1000)&\"x\"))".to_string(),
        ] {
            for formula in [formula.clone(), format!("_xlfn.LET(_xlpm.s,0,{formula})")] {
                let (value, _) = lambda_calls(&formula);
                assert_eq!(value, err(ErrorValue::Num), "{formula}");
            }
        }
    }

    /// a block of keys pays for the values its searches visit, so keys an
    /// exact match finds at once cost one read each rather than a full scan.
    #[test]
    fn a_block_of_keys_pays_for_its_searches() {
        for formula in [
            "SUM(MATCH(_xlfn.SEQUENCE(2000,1,1,0),_xlfn.SEQUENCE(2000),0))",
            "SUM(_xlfn.XMATCH(_xlfn.SEQUENCE(2000,1,1,0),_xlfn.SEQUENCE(2000)))",
            "SUM(_xlfn.XLOOKUP(_xlfn.SEQUENCE(2000,1,1,0),_xlfn.SEQUENCE(2000),_xlfn.SEQUENCE(2000)))",
        ] {
            for formula in [
                formula.to_string(),
                format!("_xlfn.LET(_xlpm.s,0,{formula})"),
            ] {
                assert_eq!(lambda_calls(&formula).0, num(2000.0), "{formula}");
            }
        }
    }

    fn with_text_budget(workbook: &Workbook, formula: &str, bytes: u64) -> (CellValue, bool) {
        let budget = Rc::new(EvaluationBudget::with_text(
            MAX_RECALCULATION_CELL_VISITS,
            bytes,
        ));
        let context = EvalContext::with_budget(workbook, SheetId(0), budget);
        let value = evaluate(&parse_formula(formula).unwrap(), &context);
        (value, context.has_unhandled_budget_error())
    }

    /// text an array builds or copies counts against a byte budget as it is
    /// kept: generated strings, broadcasts, binding reads, reference reads
    /// and concatenations all stop at the limit, where their element counts
    /// alone are cheap.
    #[test]
    fn text_arrays_stay_within_the_text_budget() {
        let mut workbook = Workbook::default();
        let mut sheet = Sheet::new("Data");
        sheet.set_cell(
            CellRef::new(0, 0),
            Cell {
                value: CellValue::Text {
                    value: "x".repeat(32_767),
                },
                ..Cell::default()
            },
        );
        workbook.sheets.push(sheet);
        for formula in [
            "SUM(LEN(REPT(\"x\",_xlfn.SEQUENCE(1000,1,32767,0))))",
            "ROWS(IF(_xlfn.SEQUENCE(1000)>0,REPT(\"x\",32767)))",
            "SUM(LEN(_xlfn.SEQUENCE(1000)&REPT(\"x\",30000)))",
            "ROWS(_xlfn.LET(_xlpm.x,REPT(\"x\",32767),_xlfn.MAKEARRAY(1000,1,_xlfn.LAMBDA(_xlpm.r,_xlpm.c,_xlpm.x))))",
            "ROWS(IF(_xlfn.SEQUENCE(1000)>0,A1))",
            "ROWS(_xlfn.VSTACK(A1,A1,A1,A1,A1,A1,A1,A1,A1,A1,A1,A1,A1,A1,A1,A1,A1,A1,A1,A1,A1,A1,A1,A1,A1,A1,A1,A1,A1,A1,A1,A1,A1,A1,A1,A1,A1,A1,A1,A1))",
        ] {
            for formula in [
                formula.to_string(),
                format!("_xlfn.LET(_xlpm.s,0,{formula})"),
            ] {
                let (value, refused) = with_text_budget(&workbook, &formula, 1 << 20);
                assert_eq!(value, err(ErrorValue::Num), "{formula}");
                assert!(refused, "{formula}");
            }
        }
        assert_eq!(
            with_text_budget(&workbook, "ROWS(IF(_xlfn.SEQUENCE(100)>0,\"ab\"))", 1 << 20),
            (num(100.0), false)
        );
    }

    /// a selection charges each cell's text before copying it, so repeating
    /// one long string half a million times stops at the byte budget after a
    /// few dozen copies.
    #[test]
    fn selections_pay_for_each_copy_before_making_it() {
        let mut workbook = Workbook::default();
        workbook.sheets.push(Sheet::new("Data"));
        for formula in [
            "ROWS(_xlfn.CHOOSECOLS(REPT(\"x\",32767),_xlfn.SEQUENCE(1,500000,1,0)))",
            "ROWS(_xlfn.CHOOSEROWS(REPT(\"x\",32767),_xlfn.SEQUENCE(500000,1,1,0)))",
        ] {
            crate::array::COPIES.with(|copies| copies.set(0));
            let (value, refused) = with_text_budget(&workbook, formula, 1 << 20);
            assert_eq!((value, refused), (err(ErrorValue::Num), true), "{formula}");
            let copies = crate::array::COPIES.with(|copies| copies.get());
            assert!(copies <= (1 << 20) / 32767, "{formula}: {copies} copies");
        }
    }

    /// the default limits stop a 16 GB `REPT` block after a few
    /// megabytes, and a spill charges the copies it lays out.
    #[test]
    fn a_text_bomb_stops_at_the_default_limits() {
        let mut workbook = Workbook::default();
        workbook.sheets.push(Sheet::new("Data"));
        let context = EvalContext::new(&workbook, SheetId(0));
        let formula = "SUM(REPT(\"x\",_xlfn.SEQUENCE(500000,1,32767,0)))";
        assert_eq!(
            evaluate(&parse_formula(formula).unwrap(), &context),
            err(ErrorValue::Num)
        );
        assert!(context.has_unhandled_budget_error());

        let budget = Rc::new(EvaluationBudget::with_text(
            MAX_RECALCULATION_CELL_VISITS,
            1 << 20,
        ));
        let context = EvalContext::with_budget(&workbook, SheetId(0), budget);
        let range = xlsx_model::CellRange::parse_a1("A1:A1000").unwrap();
        let spill = crate::array::evaluate_spill(
            &parse_formula("REPT(\"x\",32767)").unwrap(),
            &context,
            range.start,
            Some(range),
        );
        assert!(
            spill
                .values
                .iter()
                .all(|value| *value == err(ErrorValue::Num))
        );
        assert!(context.has_unhandled_budget_error());
    }

    /// a formula whose text outgrows the recalculation's byte budget keeps its
    /// cached value, as a formula over the cell budget does.
    #[test]
    fn a_text_bomb_keeps_the_cached_values() {
        let mut workbook = Workbook::default();
        let mut sheet = Sheet::new("Data");
        for col in 0..12 {
            sheet.set_cell(
                CellRef::new(0, col),
                Cell {
                    value: CellValue::Number { value: 7.0 },
                    formula: Some("SUM(LEN(REPT(\"x\",_xlfn.SEQUENCE(500000,1,32767,0))))".into()),
                    style: None,
                },
            );
        }
        workbook.sheets.push(sheet);
        let (_, result) = crate::rebuild_and_recalc_all(&mut workbook, None);
        assert_eq!(result.limited_cells.len(), 12);
        for col in 0..12 {
            assert_eq!(
                workbook.value(SheetId(0), CellRef::new(0, col)),
                CellValue::Number { value: 7.0 }
            );
        }
    }

    /// the value, the stepped work and the cells spent evaluating `formula`
    /// on a budget of `cells`.
    fn stepped(formula: &str, cells: u64) -> (CellValue, u64, u64) {
        let mut workbook = Workbook::default();
        workbook.sheets.push(Sheet::new("Data"));
        crate::array::STEPS.with(|steps| steps.set(0));
        let budget = Rc::new(EvaluationBudget::new(cells));
        let context = EvalContext::with_budget(&workbook, SheetId(0), Rc::clone(&budget));
        let value = evaluate(&parse_formula(formula).unwrap(), &context);
        let steps = crate::array::STEPS.with(|steps| steps.get());
        (value, steps, cells - budget.remaining.get())
    }

    /// a charge the budget refuses stops its work before any of it runs: a
    /// lifted call, a broadcast product, and a sort's output or comparisons.
    #[test]
    fn refused_work_never_starts() {
        let lifted = vec!["FALSE,0"; 1000].join(",");
        for formula in [
            format!("SUM(_xlfn.IFS(_xlfn.SEQUENCE(1000)<0,0,{lifted},TRUE,1))"),
            "SUMPRODUCT(_xlfn.SEQUENCE(2000),_xlfn.SEQUENCE(1,2000))".to_string(),
        ] {
            let (value, steps, _) = stepped(&formula, MAX_RECALCULATION_CELL_VISITS);
            assert_eq!((value, steps), (err(ErrorValue::Num), 0), "{formula}");
        }
        let (_, _, reading) = stepped(
            "ROWS(_xlfn.SEQUENCE(4096,1,4096,-1))",
            MAX_RECALCULATION_CELL_VISITS,
        );
        let comparisons = 4096 * 13 / 16;
        for (formula, keys) in [
            ("ROWS(_xlfn._xlws.SORT(_xlfn.SEQUENCE(4096,1,4096,-1)))", 0),
            (
                "ROWS(_xlfn.SORTBY(_xlfn.SEQUENCE(4096,1,4096,-1),_xlfn.SEQUENCE(4096)))",
                4096,
            ),
        ] {
            let output = reading + keys + 4096;
            let (value, steps, spent) = stepped(formula, MAX_RECALCULATION_CELL_VISITS);
            assert_eq!(
                (value, spent),
                (num(4096.0), output + comparisons),
                "{formula}"
            );
            assert!(steps > 0, "{formula}");
            for cells in [output - 1, output + comparisons - 1] {
                let (value, steps, _) = stepped(formula, cells);
                assert_eq!(
                    (value, steps),
                    (err(ErrorValue::Num), 0),
                    "{formula} on {cells}"
                );
            }
        }
    }

    /// a lookup pays for the values each key's search visits as it visits
    /// them: keys found at once cost one visit each, from either end, and a
    /// block of misses stops once its visits outrun the formula's budget.
    #[test]
    fn lookups_visit_only_what_they_pay_for() {
        for (formula, total) in [
            (
                "SUM(_xlfn.XMATCH(_xlfn.SEQUENCE(100000,1,1,0),_xlfn.SEQUENCE(500000)))",
                100_000.0,
            ),
            (
                "SUM(_xlfn.XMATCH(_xlfn.SEQUENCE(100000,1,500000,0),_xlfn.SEQUENCE(500000),0,-1))",
                5e10,
            ),
            (
                "SUM(MATCH(_xlfn.SEQUENCE(100000,1,1,0),_xlfn.SEQUENCE(500000),0))",
                100_000.0,
            ),
            (
                "SUM(_xlfn.XLOOKUP(_xlfn.SEQUENCE(100000,1,1,0),_xlfn.SEQUENCE(300000),_xlfn.SEQUENCE(300000)))",
                100_000.0,
            ),
        ] {
            let (value, steps, _) = stepped(formula, MAX_RECALCULATION_CELL_VISITS);
            assert_eq!((value, steps), (num(total), 100_000), "{formula}");
        }
        let (value, steps, _) = stepped(
            "SUM(MATCH(_xlfn.SEQUENCE(2000),_xlfn.SEQUENCE(2000,1,-1),0))",
            MAX_RECALCULATION_CELL_VISITS,
        );
        assert_eq!(value, err(ErrorValue::Num));
        assert!(steps <= MAX_EVALUATION_CELL_VISITS + 2000, "{steps}");
    }

    /// numeric spills share the recalculation's budget however many anchors
    /// a workbook holds, and a spill the budget refuses writes only its anchor.
    #[test]
    fn numeric_spills_share_the_recalculation_budget() {
        let workbook = Workbook::default();
        let budget = Rc::new(EvaluationBudget::new(1_000_000));
        let formula = parse_formula("1").unwrap();
        let mut written = Vec::new();
        for col in 0..10 {
            let range =
                xlsx_model::CellRange::new(CellRef::new(0, col), CellRef::new(262_143, col));
            let context = EvalContext::with_budget(&workbook, SheetId(0), Rc::clone(&budget));
            let spill = crate::array::evaluate_spill(&formula, &context, range.start, Some(range));
            if spill.values == [err(ErrorValue::Num)] {
                assert_eq!(
                    spill.range,
                    xlsx_model::CellRange::new(range.start, range.start)
                );
            } else {
                assert!(spill.values.iter().all(|value| *value == num(1.0)));
                written.push(spill.values.len());
            }
        }
        assert_eq!(written, [262_144; 3]);
    }

    /// an array builtin that falls back to its scalar form evaluates its
    /// arguments again, so nesting one in another's arguments doubles the work
    /// per level; the budget still bounds it.
    #[test]
    fn nested_scalar_fallbacks_stay_within_the_budget() {
        let mut workbook = Workbook::default();
        workbook.sheets.push(Sheet::new("Data"));
        for wrapper in ["SUM({})", "ABS(SUM({}))", "COUNTA({})", "LEN(CONCAT({}))"] {
            let mut formula = "_xlfn.LET(_xlpm.x,1,_xlpm.x)".to_string();
            for _ in 0..40 {
                formula = wrapper.replace("{}", &formula);
            }
            let budget = Rc::new(EvaluationBudget::new(10_000));
            let context = EvalContext::with_budget(&workbook, SheetId(0), budget);
            evaluate(&parse_formula(&formula).unwrap(), &context);
            assert!(context.has_unhandled_budget_error(), "{wrapper}");
        }
    }

    /// legitimate large formulas over a stale cache recalculate in full, on
    /// open and again after an input they read or look up changes.
    #[test]
    fn large_formulas_recalculate_over_a_populated_cache() {
        let mut data = Sheet::new("Data");
        for row in 0..100_000 {
            data.set_cell(CellRef::new(row, 0), number(f64::from(row + 1)));
        }
        let formulas = [
            ("B1", "SUMPRODUCT(A1:A100000,A1:A100000)"),
            ("B2", "COUNTIF(A:A,\">50000\")"),
            ("B3", "COUNTBLANK(A:A)"),
            (
                "B4",
                "SUM(MATCH(_xlfn.SEQUENCE(2000,1,1,0),_xlfn.SEQUENCE(2000),0))",
            ),
            (
                "B5",
                "SUM(_xlfn.MAKEARRAY(200000,1,_xlfn.LAMBDA(_xlpm.r,_xlpm.c,_xlpm.r)))",
            ),
            ("B6", "_xlfn.XLOOKUP(99999,A:A,A:A)"),
            ("B7", "SUMPRODUCT(--(A1:A100000>99990))"),
            ("B8", "SUMPRODUCT(A:A,Other!A:A)"),
            ("B9", "MATCH(100001,A1:A100000,0)"),
            ("B10", "_xlfn.XLOOKUP(100001,A:A,A:A,\"none\")"),
            ("B11", "VLOOKUP(100001,A:A,1,FALSE)"),
            (
                "B12",
                "SUM(_xlfn.XMATCH(_xlfn.SEQUENCE(50,1,100001,0),A1:A2000))",
            ),
        ];
        for (address, formula) in formulas {
            data.set_cell(
                CellRef::parse_a1(address).unwrap(),
                Cell {
                    value: CellValue::Number { value: -1.0 },
                    formula: Some(formula.into()),
                    style: None,
                },
            );
        }
        let mut other = Sheet::new("Other");
        for row in 0..10 {
            other.set_cell(CellRef::new(row, 0), number(1.0));
        }
        let mut workbook = Workbook::default();
        workbook.sheets.push(data);
        workbook.sheets.push(other);
        let values = |workbook: &Workbook| {
            formulas
                .iter()
                .map(|(address, _)| workbook.value(SheetId(0), CellRef::parse_a1(address).unwrap()))
                .collect::<Vec<_>>()
        };

        let (mut graph, result) = crate::rebuild_and_recalc_all(&mut workbook, None);
        assert!(
            result.limited_cells.is_empty(),
            "{:?}",
            result.limited_cells
        );
        let missing = err(ErrorValue::NA);
        let opened = [
            num(333_338_333_350_000.0),
            num(50_000.0),
            num(948_576.0),
            num(2_000.0),
            num(20_000_100_000.0),
            num(99_999.0),
            num(10.0),
            num(55.0),
            missing.clone(),
            CellValue::Text {
                value: "none".into(),
            },
            missing.clone(),
            missing,
        ];
        assert_eq!(values(&workbook), opened.to_vec());

        let first = CellRef::new(0, 0);
        workbook
            .sheet_mut(SheetId(0))
            .unwrap()
            .set_cell(first, number(100_001.0));
        let result = crate::recalc_after(&mut workbook, &mut graph, &[(SheetId(0), first)], None);
        assert!(
            result.limited_cells.is_empty(),
            "{:?}",
            result.limited_cells
        );
        let edited = [
            333_348_333_550_000.0,
            50_001.0,
            948_576.0,
            2_000.0,
            20_000_100_000.0,
            99_999.0,
            11.0,
            100_055.0,
            1.0,
            100_001.0,
            100_001.0,
            50.0,
        ];
        assert_eq!(values(&workbook), edited.map(num).to_vec());
    }

    /// every cell of a workbook built to exhaust the recalculation keeps its
    /// cached value, and the callbacks it runs stay bounded by the budget.
    #[test]
    fn a_hostile_workbook_stays_within_the_recalculation_budget() {
        let mut workbook = Workbook::default();
        let mut sheet = Sheet::new("Data");
        for col in 0..12 {
            sheet.set_cell(
                CellRef::new(0, col),
                Cell {
                    value: CellValue::Number { value: 7.0 },
                    formula: Some(
                        "SUM(_xlfn.MAKEARRAY(1000000,1,_xlfn.LAMBDA(_xlpm.rr,_xlpm.cc,SUM(_xlfn.SEQUENCE(1000000)))))"
                            .into(),
                    ),
                    style: None,
                },
            );
        }
        workbook.sheets.push(sheet);
        LAMBDA_CALLS.with(|count| count.set(0));
        let (_, result) = crate::rebuild_and_recalc_all(&mut workbook, None);
        assert!(LAMBDA_CALLS.with(|count| count.get()) <= 12);
        assert_eq!(result.limited_cells.len(), 12);
        for col in 0..12 {
            assert_eq!(
                workbook.value(SheetId(0), CellRef::new(0, col)),
                CellValue::Number { value: 7.0 }
            );
        }
    }
}
