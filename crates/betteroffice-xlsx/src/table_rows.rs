//! The formulas that rows put into a table take from its columns.

use xlsx_calc::lexer::{TokKind, lex_for_rewrite};
use xlsx_model::{CellRange, CellRef, CellValue, Sheet, Workbook};
use xlsx_ops::{CellState, Op};

/// The most formulas one insert writes, and the most text in them; a larger one leaves its rows
/// blank, and so does a large one on a sheet that holds much formula text already. All stay well
/// within what a save can write.
const MAX_FILLED: usize = 100_000;
const MAX_FILLED_BYTES: usize = 8 << 20;
const MAX_SHEET_BYTES: usize = 32 << 20;

/// The cells to write into rows `op` has just inserted into a table of `workbook`. A column gets
/// its formula where the rows on both sides agree on it, or, at the edge of the data, where it
/// reads nothing but its own row. In doubt a cell stays blank.
pub(crate) fn column_formulas(workbook: &Workbook, op: &Op) -> Vec<Op> {
    let &Op::InsertRows { sheet, at, count } = op else {
        return Vec::new();
    };
    let Some(cells) = workbook.sheet(sheet) else {
        return Vec::new();
    };
    let next = at.saturating_add(count);
    let looks = workbook.styles.cell_xfs.len().max(1);
    let tables = || {
        let on_sheet = workbook.tables.iter().filter(|table| table.sheet == sheet);
        on_sheet.filter_map(|table| {
            let first = table.range.start.row + table.header_rows;
            let past = (table.range.end.row + 1).saturating_sub(table.totals_rows);
            let inside = count > 0 && at >= first && next <= past;
            let sides = ((at > first).then(|| at - 1), (next < past).then_some(next));
            inside.then_some((table.range.start.col..=table.range.end.col, sides))
        })
    };
    if tables().next().is_none() {
        return Vec::new();
    }
    let around = &Around::new(cells, at, next);
    let columns = || {
        tables().flat_map(move |(cols, (above, below))| {
            cols.filter_map(move |col| Some((col, around.column(col, above, below)?)))
        })
    };
    // what cannot be written whole is not begun
    let rows = count as usize;
    let agreeing = columns().filter(|(col, column)| {
        let first = CellRef::new(at, *col);
        column.moved_to(first).is_some()
    });
    if agreeing.take(MAX_FILLED / rows + 1).count() * rows > MAX_FILLED {
        return Vec::new();
    }
    let mut filled = Vec::new();
    let (mut written, mut text) = (0, 0);
    for (col, column) in columns() {
        // all new rows have the same look, so one of them tells it
        let look = cells.inherited_style(CellRef::new(at, col));
        let style = look.filter(|&style| (style as usize) < looks);
        let before = filled.len();
        for row in at..next {
            let at = CellRef::new(row, col);
            let formula = column.moved_to(at);
            written += 1;
            text += formula.as_ref().map_or(0, String::len);
            if written > MAX_FILLED || text > MAX_FILLED_BYTES {
                return Vec::new();
            }
            let Some(formula) = formula else {
                filled.truncate(before);
                break;
            };
            let cell = CellState {
                value: CellValue::Empty,
                formula: Some(formula),
                style,
            };
            filled.push(Op::SetCell { sheet, at, cell });
        }
    }
    if text > MAX_FILLED_BYTES / 16 {
        let formulas = cells
            .iter_cells()
            .filter_map(|(_, cell)| cell.formula.as_ref());
        let held: usize = formulas.map(String::len).sum();
        if held + text > MAX_SHEET_BYTES {
            return Vec::new();
        }
    }
    filled
}

/// The formula a column of a table has beside the new rows, and where they are between two rows
/// the one on the other side.
struct Column<'a> {
    from: CellRef,
    formula: &'a str,
    other: Option<(CellRef, &'a str)>,
}

impl Column<'_> {
    /// The formula at `at`, `None` where the rows on both sides differ.
    fn moved_to(&self, at: CellRef) -> Option<String> {
        let moved = xlsx_parse::translate_formula(self.formula, self.from, at).ok()?;
        let agree = self.other.is_none_or(|(from, formula)| {
            xlsx_parse::translate_formula(formula, from, at).is_ok_and(|other| other == moved)
        });
        agree.then_some(moved)
    }
}

/// The new rows of a sheet, and what stands in the way of a formula in and beside them.
struct Around<'a> {
    sheet: &'a Sheet,
    first: u32,
    arrays: Vec<CellRange>,
    merges: Vec<CellRange>,
}

impl<'a> Around<'a> {
    fn new(sheet: &'a Sheet, at: u32, next: u32) -> Self {
        let near = |range: &CellRange| range.end.row + 1 >= at && range.start.row <= next;
        Self {
            sheet,
            first: at,
            arrays: sheet
                .array_formulas()
                .map(|(_, range)| range)
                .filter(near)
                .collect(),
            merges: sheet.merges.iter().copied().filter(near).collect(),
        }
    }

    /// What the rows `above` and `below` the new ones give for `col`, nothing where a merge covers
    /// the new ones.
    fn column(&self, col: u32, above: Option<u32>, below: Option<u32>) -> Option<Column<'a>> {
        let new = CellRef::new(self.first, col);
        if self.merges.iter().any(|range| range.contains(new)) {
            return None;
        }
        let (from, formula) = self.source(above.or(below)?, col)?;
        let other = match above.and(below) {
            Some(below) => Some(self.source(below, col)?),
            None if reads_its_row(formula, from.row) => None,
            None => return None,
        };
        Some(Column {
            from,
            formula,
            other,
        })
    }

    fn source(&self, row: u32, col: u32) -> Option<(CellRef, &'a str)> {
        let at = CellRef::new(row, col);
        let formula = self.sheet.cell(at)?.formula.as_deref()?;
        let own = !self.arrays.iter().any(|range| range.contains(at));
        (own && !formula.trim().is_empty()).then_some((at, formula))
    }
}

/// Whether every cell `formula` names stands in `row` of its own sheet, by a relative row. Names
/// and parts of tables read the same from every row.
fn reads_its_row(formula: &str, row: u32) -> bool {
    let own = |cell: &CellRef| cell.row == row && !cell.abs_row;
    lex_for_rewrite(formula).is_ok_and(|tokens| {
        tokens.iter().all(|token| match &token.kind {
            TokKind::Ref { sheet, cell } => sheet.is_none() && own(cell),
            TokKind::Range { sheet, range } => {
                sheet.is_none() && own(&range.start) && own(&range.end)
            }
            TokKind::ColumnRange { .. }
            | TokKind::RowRange { .. }
            | TokKind::ThreeDRef { .. }
            | TokKind::ExternalRef(_)
            | TokKind::ErrLit(_) => false,
            _ => true,
        })
    })
}
