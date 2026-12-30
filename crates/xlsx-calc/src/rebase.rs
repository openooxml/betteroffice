//! A formula with relative references as another cell reads it.

use xlsx_model::addr::{MAX_COLS, MAX_ROWS};
use xlsx_model::{CellRange, CellRef, ErrorValue};

use crate::parser::{Expr, parse_formula_for_rewrite};
use crate::{ColumnRange, RowRange};

/// `formula` as written for `to` where it was written for `from`, and whether it still says all it
/// said. A reference that leaves the sheet comes in again on the other side, as Excel reads it; an
/// area whose ends part that way has no such form and becomes `#REF!`. `None` for a formula that
/// does not parse.
#[doc(hidden)]
pub fn rebased_formula(formula: &str, from: CellRef, to: CellRef) -> Option<(String, bool)> {
    if (from.row, from.col) == (to.row, to.col) {
        return Some((formula.to_owned(), true));
    }
    let expr = parse_formula_for_rewrite(formula).ok()?;
    let mut shift = Shift {
        rows: i64::from(to.row) - i64::from(from.row),
        cols: i64::from(to.col) - i64::from(from.col),
        changed: false,
        whole: true,
    };
    let rebased = shift.expr(&expr);
    let text = match shift.changed {
        true => rebased.to_formula(),
        false => formula.to_owned(),
    };
    Some((text, shift.whole))
}

struct Shift {
    rows: i64,
    cols: i64,
    changed: bool,
    whole: bool,
}

fn index(index: u32, by: i64, absolute: bool, limit: u32) -> u32 {
    match absolute {
        true => index,
        false => (i64::from(index) + by).rem_euclid(i64::from(limit)) as u32,
    }
}

/// Both ends of a span; `None` where only one of them comes in on the other side.
fn span(ends: [(u32, bool); 2], by: i64, limit: u32) -> Option<[u32; 2]> {
    let [(start, abs_start), (end, abs_end)] = ends;
    // all rows or columns are all of them from anywhere
    if (start, end) == (0, limit - 1) && abs_start == abs_end {
        return Some([start, end]);
    }
    let moved = [
        index(start, by, abs_start, limit),
        index(end, by, abs_end, limit),
    ];
    ((moved[0] <= moved[1]) == (start <= end)).then_some(moved)
}

impl Shift {
    fn reference(&self, expr: &Expr) -> Option<Expr> {
        Some(match expr {
            Expr::Ref { sheet, cell } => Expr::Ref {
                sheet: sheet.clone(),
                cell: CellRef {
                    row: index(cell.row, self.rows, cell.abs_row, MAX_ROWS),
                    col: index(cell.col, self.cols, cell.abs_col, MAX_COLS),
                    ..*cell
                },
            },
            Expr::Range { sheet, range } => {
                let CellRange { start, end } = *range;
                let rows = [(start.row, start.abs_row), (end.row, end.abs_row)];
                let cols = [(start.col, start.abs_col), (end.col, end.abs_col)];
                let [top, bottom] = span(rows, self.rows, MAX_ROWS)?;
                let [left, right] = span(cols, self.cols, MAX_COLS)?;
                Expr::Range {
                    sheet: sheet.clone(),
                    range: CellRange {
                        start: CellRef {
                            row: top,
                            col: left,
                            ..start
                        },
                        end: CellRef {
                            row: bottom,
                            col: right,
                            ..end
                        },
                    },
                }
            }
            Expr::ColumnRange { sheet, range } => {
                let ends = [(range.start, range.abs_start), (range.end, range.abs_end)];
                let [start, end] = span(ends, self.cols, MAX_COLS)?;
                Expr::ColumnRange {
                    sheet: sheet.clone(),
                    range: ColumnRange {
                        start,
                        end,
                        ..*range
                    },
                }
            }
            Expr::RowRange { sheet, range } => {
                let ends = [(range.start, range.abs_start), (range.end, range.abs_end)];
                let [start, end] = span(ends, self.rows, MAX_ROWS)?;
                Expr::RowRange {
                    sheet: sheet.clone(),
                    range: RowRange {
                        start,
                        end,
                        ..*range
                    },
                }
            }
            _ => expr.clone(),
        })
    }

    fn expr(&mut self, expr: &Expr) -> Expr {
        match expr {
            Expr::Unary { op, expr } => Expr::Unary {
                op: *op,
                expr: Box::new(self.expr(expr)),
            },
            Expr::Percent(expr) => Expr::Percent(Box::new(self.expr(expr))),
            Expr::Binary { op, lhs, rhs } => Expr::Binary {
                op: *op,
                lhs: Box::new(self.expr(lhs)),
                rhs: Box::new(self.expr(rhs)),
            },
            Expr::RangeJoin { start, end } => Expr::RangeJoin {
                start: Box::new(self.expr(start)),
                end: Box::new(self.expr(end)),
            },
            Expr::FuncCall { name, func, args } => Expr::FuncCall {
                name: name.clone(),
                func: *func,
                args: args.iter().map(|arg| self.expr(arg)).collect(),
            },
            _ => {
                let shifted = self.reference(expr).unwrap_or_else(|| {
                    self.whole = false;
                    Expr::Error(ErrorValue::Ref)
                });
                self.changed |= shifted != *expr;
                shifted
            }
        }
    }
}

#[cfg(test)]
mod tests {
    use super::*;

    #[test]
    fn a_formula_reads_the_same_cells_from_another_cell() {
        let cell = |a1: &str| CellRef::parse_a1(a1).unwrap();
        for (formula, from, to, expected, whole) in [
            ("A3>$B$2", "B1", "B2", "A4>$B$2", true),
            ("B1>0", "C1", "A2", "XFD2>0", true),
            ("XFD2>0", "A2", "B2", "A2>0", true),
            (
                "COUNTIF(A1:A1048576,A1)",
                "A1",
                "A2",
                "COUNTIF(A1:A1048576,A2)",
                true,
            ),
            ("COUNTIF(A:A,A1)", "A1", "A5", "COUNTIF(A:A,A5)", true),
            ("SUM(A1:A3)", "A3", "A1", "SUM(#REF!)", false),
            ("SUM(A1:B1)", "C1", "A1", "SUM(XFC1:XFD1)", true),
            (" a1 ", "A1", "A1", " a1 ", true),
        ] {
            let read = rebased_formula(formula, cell(from), cell(to));
            assert_eq!(read, Some((expected.to_owned(), whole)), "{formula}");
        }
        assert_eq!(rebased_formula("A1+", cell("A1"), cell("A2")), None);
    }
}
