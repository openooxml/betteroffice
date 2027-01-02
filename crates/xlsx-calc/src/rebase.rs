//! A formula with relative references as another cell reads it.

use xlsx_model::addr::{MAX_COLS, MAX_ROWS};
use xlsx_model::{CellRange, CellRef, ErrorValue};

use crate::parser::{Expr, parse_formula_for_rewrite};
use crate::{ColumnRange, RowRange};

/// `formula` as written for `to` where it was written for `from`, and whether it still says all it
/// said. A reference that leaves the sheet comes in again on the other side; an
/// area whose ends part that way has no such form and becomes `#REF!`. `None` for a formula that
/// does not parse, or that links to another workbook: the parser hands a link over as a name.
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
        linked: false,
    };
    let rebased = shift.expr(&expr);
    if shift.linked {
        return None;
    }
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
    linked: bool,
}

fn index(index: u32, by: i64, absolute: bool, limit: u32) -> u32 {
    match absolute {
        true => index,
        false => (i64::from(index) + by).rem_euclid(i64::from(limit)) as u32,
    }
}

/// Both ends of a span, each moved for itself, the first one first again where a loose end has
/// passed a fixed one. `None` where only one of them comes in on the other side.
fn span(ends: [(u32, bool); 2], by: i64, limit: u32) -> Option<[(u32, bool); 2]> {
    let [(start, abs_start), (end, abs_end)] = ends;
    // all rows or columns are all of them from anywhere
    if (start, end) == (0, limit - 1) && abs_start == abs_end {
        return Some(ends);
    }
    let mut moved = ends.map(|(at, absolute)| (index(at, by, absolute, limit), absolute));
    if (moved[0].0 <= moved[1].0) == (start <= end) {
        return Some(moved);
    }
    let loose = i64::from(if abs_start { end } else { start }) + by;
    moved.sort_by_key(|&(at, _)| at);
    (abs_start != abs_end && (0..i64::from(limit)).contains(&loose)).then_some(moved)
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
                let corner = |(row, abs_row), (col, abs_col)| CellRef {
                    row,
                    col,
                    abs_row,
                    abs_col,
                };
                Expr::Range {
                    sheet: sheet.clone(),
                    range: CellRange {
                        start: corner(top, left),
                        end: corner(bottom, right),
                    },
                }
            }
            Expr::ColumnRange { sheet, range } => {
                let ends = [(range.start, range.abs_start), (range.end, range.abs_end)];
                let [(start, abs_start), (end, abs_end)] = span(ends, self.cols, MAX_COLS)?;
                Expr::ColumnRange {
                    sheet: sheet.clone(),
                    range: ColumnRange {
                        start,
                        end,
                        abs_start,
                        abs_end,
                    },
                }
            }
            Expr::RowRange { sheet, range } => {
                let ends = [(range.start, range.abs_start), (range.end, range.abs_end)];
                let [(start, abs_start), (end, abs_end)] = span(ends, self.rows, MAX_ROWS)?;
                Expr::RowRange {
                    sheet: sheet.clone(),
                    range: RowRange {
                        start,
                        end,
                        abs_start,
                        abs_end,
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
            Expr::Name { name, .. } => {
                self.linked |= name.starts_with('[') && !name.starts_with("[0]!");
                expr.clone()
            }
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
            ("SUM(B4:B$5)", "A1", "A2", "SUM(B5:B$5)", true),
            ("SUM(B4:B$5)", "A1", "A3", "SUM(B$5:B6)", true),
            ("SUM(B$5:B6)", "A3", "A1", "SUM(B4:B$5)", true),
            ("SUM(B1:$C2)", "A1", "C2", "SUM($C2:D3)", true),
            ("SUM(4:$5)", "A1", "A3", "SUM($5:6)", true),
            ("SUM(B:$C)", "A1", "C1", "SUM($C:D)", true),
            ("SUM(B1:B$5)", "A2", "A1", "SUM(#REF!)", false),
            (" a1 ", "A1", "A1", " a1 ", true),
        ] {
            let read = rebased_formula(formula, cell(from), cell(to));
            assert_eq!(read, Some((expected.to_owned(), whole)), "{formula}");
        }
        for formula in ["A1+", "[1]Data!A2>0", "SUM(A1,[1]!Rate)"] {
            assert_eq!(rebased_formula(formula, cell("A1"), cell("A2")), None);
        }
    }
}
