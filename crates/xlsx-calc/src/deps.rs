//! dependency extraction: the set of cells/ranges a formula reads.

use hashbrown::HashSet;

use xlsx_model::{CellRange, CellRef};

#[cfg(test)]
use crate::lexer::{TokKind, lex_for_evaluation};
use crate::parser::{Expr, UnaryOp};
use crate::reference::offset_rect;

/// collect every reference a formula reads as `(sheet, range)` pairs;
/// `sheet` is `None` for unqualified refs. order-preserving, de-duplicated.
pub fn references(expr: &Expr) -> Vec<(Option<String>, CellRange)> {
    let mut out = Vec::new();
    let mut seen = HashSet::new();
    walk(expr, &mut out, &mut seen);
    out
}

/// whether a formula reads another workbook through a sheet or name qualifier
/// that opens with a workbook index, as in `'[1]Other sheet'!C3`. the package
/// carries none of that workbook's cells, so its cached result stands.
pub fn reads_other_workbook(expr: &Expr) -> bool {
    match expr {
        Expr::Ref { sheet, .. }
        | Expr::Range { sheet, .. }
        | Expr::ColumnRange { sheet, .. }
        | Expr::RowRange { sheet, .. }
        | Expr::Name { scope: sheet, .. } => sheet.as_deref().is_some_and(names_other_workbook),
        Expr::ArrayLiteral { values: args, .. } | Expr::FuncCall { args, .. } => {
            args.iter().any(reads_other_workbook)
        }
        Expr::Unary { expr, .. } | Expr::Percent(expr) => reads_other_workbook(expr),
        Expr::Binary { lhs, rhs, .. } => reads_other_workbook(lhs) || reads_other_workbook(rhs),
        Expr::RangeJoin { start, end } => reads_other_workbook(start) || reads_other_workbook(end),
        Expr::Number(_)
        | Expr::Literal(_)
        | Expr::Text(_)
        | Expr::Bool(_)
        | Expr::Error(_)
        | Expr::TableRef { .. } => false,
    }
}

/// whether a sheet or name qualifier opens with a workbook index, as `[1]Data` does.
pub(crate) fn names_other_workbook(qualifier: &str) -> bool {
    qualifier
        .strip_prefix('[')
        .is_some_and(|rest| workbook_index_len(rest).is_some())
}

/// Whether the text is a single reference qualified by a workbook index.
#[cfg(test)]
pub(crate) fn is_indexed_workbook_reference(source: &str) -> bool {
    lex_for_evaluation(source, None).is_ok_and(|tokens| {
        let [token] = tokens.as_slice() else {
            return false;
        };
        matches!(token.kind, TokKind::ExternalRef(_))
            && names_other_workbook(source[token.start..].trim_start_matches('\''))
    })
}

/// Whether an unreadable defined name may refer to another workbook.
pub(crate) fn mentions_workbook_index(source: &str) -> bool {
    source
        .split('[')
        .skip(1)
        .any(|rest| workbook_index_len(rest).is_some())
}

/// the digits of an index before its closing `]`.
fn workbook_index_len(rest: &str) -> Option<usize> {
    let digits = rest.bytes().take_while(u8::is_ascii_digit).count();
    (digits > 0 && rest.as_bytes().get(digits) == Some(&b']')).then_some(digits)
}

/// true when argument `index` is read for where it sits, not what it holds,
/// so it carries no data dependency: any reference under `ROW`/`COLUMN`/
/// `ROWS`/`COLUMNS`/`AREAS`, and `OFFSET`'s anchor.
pub fn positional_argument(name: &str, index: usize, arg: &Expr) -> bool {
    let positional = match name.to_ascii_uppercase().as_str() {
        "ROW" | "COLUMN" | "ROWS" | "COLUMNS" | "AREAS" => true,
        "OFFSET" => index == 0,
        _ => false,
    };
    positional
        && matches!(
            arg,
            Expr::Ref { .. }
                | Expr::Range { .. }
                | Expr::ColumnRange { .. }
                | Expr::RowRange { .. }
                | Expr::TableRef { .. }
                | Expr::Name { .. }
        )
}

/// what the place or size of an expression's result hangs on: the position
/// under `INDEX`, the distances under `OFFSET` and the choice of an `IF` or
/// `CHOOSE` go to `inputs`, a name to `names`, for its own place. the result of
/// any other function is not followed.
pub(crate) fn place_inputs<'e>(
    expr: &'e Expr,
    inputs: &mut Vec<&'e Expr>,
    names: &mut Vec<(&'e Option<String>, &'e str)>,
) {
    match expr {
        Expr::Name { scope, name } => names.push((scope, name)),
        Expr::FuncCall { name, args, .. } => {
            let places = match name.to_ascii_uppercase().as_str() {
                "INDEX" | "OFFSET" => 0..1,
                "IF" | "CHOOSE" => 1..args.len(),
                _ => return,
            };
            for (index, arg) in args.iter().enumerate() {
                if places.contains(&index) {
                    place_inputs(arg, inputs, names);
                } else {
                    inputs.push(arg);
                }
            }
        }
        Expr::RangeJoin { start, end } => {
            place_inputs(start, inputs, names);
            place_inputs(end, inputs, names);
        }
        Expr::Unary { expr, .. } | Expr::Percent(expr) => place_inputs(expr, inputs, names),
        Expr::Binary { lhs, rhs, .. } => {
            place_inputs(lhs, inputs, names);
            place_inputs(rhs, inputs, names);
        }
        _ => {}
    }
}

fn walk(
    expr: &Expr,
    out: &mut Vec<(Option<String>, CellRange)>,
    seen: &mut HashSet<(Option<String>, CellRange)>,
) {
    match expr {
        Expr::Ref { sheet, cell } => {
            push_unique(
                out,
                seen,
                sheet.clone(),
                CellRange {
                    start: *cell,
                    end: *cell,
                },
            );
        }
        Expr::Range { sheet, range } => {
            push_unique(out, seen, sheet.clone(), *range);
        }
        Expr::ColumnRange { sheet, range } => {
            push_unique(out, seen, sheet.clone(), range.cell_range());
        }
        Expr::RowRange { sheet, range } => {
            push_unique(out, seen, sheet.clone(), range.cell_range());
        }
        Expr::Literal(_) => {}
        Expr::ArrayLiteral { values, .. } => {
            for value in values {
                walk(value, out, seen);
            }
        }
        Expr::RangeJoin { start, end } => {
            walk(start, out, seen);
            walk(end, out, seen);
            // the ends alone miss the cells the span sweeps between them
            if let Some((sheet, range)) = range_join_span(start, end) {
                push_unique(out, seen, sheet, range);
            }
        }
        Expr::Unary { expr, .. } | Expr::Percent(expr) => walk(expr, out, seen),
        Expr::Binary { lhs, rhs, .. } => {
            walk(lhs, out, seen);
            walk(rhs, out, seen);
        }
        Expr::FuncCall { name, args, .. } => {
            for (index, arg) in args.iter().enumerate() {
                if positional_argument(name, index, arg) {
                    continue;
                }
                walk(arg, out, seen);
            }
            if name.eq_ignore_ascii_case("OFFSET")
                && let Some(Some((sheet, range))) = offset_target(args)
            {
                push_unique(out, seen, sheet, range);
            }
        }
        Expr::Number(_)
        | Expr::Text(_)
        | Expr::Bool(_)
        | Expr::Error(_)
        | Expr::TableRef { .. }
        | Expr::Name { .. } => {}
    }
}

/// the rectangle `start:end` can never reach outside, read off the source
/// alone. `None` when an end is unknowable without evaluating, which makes
/// the formula volatile rather than under-reported.
pub(crate) fn range_join_span(start: &Expr, end: &Expr) -> Option<(Option<String>, CellRange)> {
    let (sheet, first) = endpoint_span(start)?;
    let (other, second) = endpoint_span(end)?;
    if sheet != other {
        return None;
    }
    Some((
        sheet,
        CellRange::new(
            CellRef::new(
                first.start.row.min(second.start.row),
                first.start.col.min(second.start.col),
            ),
            CellRef::new(
                first.end.row.max(second.end.row),
                first.end.col.max(second.end.col),
            ),
        ),
    ))
}

/// the widest rectangle one end of a join can land in. `INDEX` cannot leave
/// the area it indexes, so that area bounds it; a static `OFFSET` resolves
/// outright, and a dynamic one is unknowable.
fn endpoint_span(expr: &Expr) -> Option<(Option<String>, CellRange)> {
    match expr {
        Expr::FuncCall { name, args, .. } if name.eq_ignore_ascii_case("INDEX") => {
            endpoint_span(args.first()?)
        }
        Expr::FuncCall { name, args, .. } if name.eq_ignore_ascii_case("OFFSET") => {
            offset_target(args)?
        }
        Expr::RangeJoin { start, end } => range_join_span(start, end),
        other => anchor_range(other),
    }
}

/// what an OFFSET reads, without evaluating it. `None`: an argument is not a
/// literal, so the caller must treat the formula as volatile. `Some(None)`:
/// the literals resolve to #REF!.
pub(crate) fn offset_target(args: &[Expr]) -> Option<Option<(Option<String>, CellRange)>> {
    if args.len() < 3 || args.len() > 5 {
        return Some(None);
    }
    let (sheet, anchor) = anchor_range(&args[0])?;
    let rows = const_int(&args[1])?;
    let cols = const_int(&args[2])?;
    let height = match args.get(3) {
        Some(arg) => Some(const_int(arg)?),
        None => None,
    };
    let width = match args.get(4) {
        Some(arg) => Some(const_int(arg)?),
        None => None,
    };
    Some(offset_rect(anchor, rows, cols, height, width).map(|rect| (sheet, rect)))
}

fn anchor_range(expr: &Expr) -> Option<(Option<String>, CellRange)> {
    match expr {
        Expr::Ref { sheet, cell } => Some((
            sheet.clone(),
            CellRange {
                start: *cell,
                end: *cell,
            },
        )),
        Expr::Range { sheet, range } => {
            Some((sheet.clone(), CellRange::new(range.start, range.end)))
        }
        Expr::ColumnRange { sheet, range } => Some((sheet.clone(), range.cell_range())),
        Expr::RowRange { sheet, range } => Some((sheet.clone(), range.cell_range())),
        _ => None,
    }
}

fn const_int(expr: &Expr) -> Option<i64> {
    match expr {
        Expr::Number(n) if n.is_finite() => Some(n.trunc() as i64),
        Expr::Unary {
            op: UnaryOp::Neg,
            expr,
        } => const_int(expr).and_then(i64::checked_neg),
        Expr::Unary {
            op: UnaryOp::Plus,
            expr,
        } => const_int(expr),
        _ => None,
    }
}

fn push_unique(
    out: &mut Vec<(Option<String>, CellRange)>,
    seen: &mut HashSet<(Option<String>, CellRange)>,
    sheet: Option<String>,
    range: CellRange,
) {
    let range = CellRange::new(
        CellRef::new(range.start.row, range.start.col),
        CellRef::new(range.end.row, range.end.col),
    );
    let entry = (sheet, range);
    if seen.insert(entry.clone()) {
        out.push(entry);
    }
}

#[cfg(test)]
mod tests {
    use super::*;
    use crate::parser::parse_formula;

    fn args(src: &str) -> Vec<Expr> {
        match parse_formula(src).unwrap() {
            Expr::FuncCall { args, .. } => args,
            other => panic!("not a call: {other:?}"),
        }
    }

    fn refs(src: &str) -> Vec<String> {
        references(&parse_formula(src).unwrap())
            .into_iter()
            .map(|(sheet, range)| match sheet {
                Some(s) => format!("{s}!{}", range.to_a1()),
                None => range.to_a1(),
            })
            .collect()
    }

    #[test]
    fn extracts_single_cell() {
        assert_eq!(refs("A1+1"), vec!["A1"]);
    }

    #[test]
    fn extracts_range_and_qualified() {
        assert_eq!(refs("SUM(A1:B2) + Sheet2!C3"), vec!["A1:B2", "Sheet2!C3"]);
    }

    #[test]
    fn a_union_reads_every_area() {
        assert_eq!(
            refs("RANK(Q17,(C17:Q17,U17:AG17),1)"),
            vec!["Q17", "C17:Q17", "U17:AG17"]
        );
        assert_eq!(
            refs("SUM(((A1,Sheet2!B1:B2),C3))"),
            vec!["A1", "Sheet2!B1:B2", "C3"]
        );
    }

    #[test]
    fn dedups_repeated_refs() {
        assert_eq!(refs("A1 + $A1 * A$1 + $A$1"), vec!["A1"]);
    }

    #[test]
    fn no_refs_for_literals() {
        assert!(refs("1 + 2 * 3").is_empty());
    }

    #[test]
    fn positional_queries_read_nothing() {
        assert!(refs("ROW($X$1)").is_empty());
        assert!(refs("COLUMN(Sheet2!C3)").is_empty());
        assert!(refs("ROWS(A1:A9)+COLUMNS(B:D)").is_empty());
        assert!(refs("ROW()").is_empty());
        assert!(refs("AREAS(A1:B2)").is_empty());
    }

    #[test]
    fn positional_queries_still_read_computed_arguments() {
        assert_eq!(refs("ROW(OFFSET(A1,B1,0))"), vec!["B1"]);
    }

    /// the two ends alone miss the cells the span sweeps between them, so a
    /// join also reports its bounding box.
    #[test]
    fn range_join_reports_the_span_between_its_ends() {
        assert_eq!(refs("SUM(A1:INDEX(A1:A9,3))"), vec!["A1", "A1:A9"]);
        assert_eq!(refs("SUM(A1:INDEX(Z1:Z9,3))"), vec!["A1", "Z1:Z9", "A1:Z9"]);
        assert_eq!(
            refs("SUM(INDEX(B2:B9,1):INDEX(D2:D9,4))"),
            vec!["B2:B9", "D2:D9", "B2:D9"]
        );
        assert_eq!(
            refs("SUM($B$4:OFFSET($B$4,0,2))"),
            vec!["B4", "D4", "B4:D4"]
        );
        // a dynamic end cannot be bounded from the source alone
        assert_eq!(refs("SUM(B4:OFFSET(B4,0,C1))"), vec!["B4", "C1"]);
    }

    #[test]
    fn finds_references_into_another_workbook() {
        for src in [
            "'[1]Other sheet'!C3",
            "IFERROR('[1]Data'!A1:A4,0)",
            "ISREF('[2]Data'!A:A)",
            "1+-'[1]Data'!A1%",
            "'[1]Book'!Rate*2",
            "{1,2}+ROW('[3]Data'!B2)",
            "A1:INDEX('[1]Data'!A1:A9,2)",
        ] {
            assert!(reads_other_workbook(&parse_formula(src).unwrap()), "{src}");
        }
        for src in [
            "'Other sheet'!C3",
            "'[x]Data'!A1",
            "'[]Data'!A1",
            "Table1[Col]",
            "\"[1]Data\"",
        ] {
            assert!(!reads_other_workbook(&parse_formula(src).unwrap()), "{src}");
        }
    }

    #[test]
    fn quoted_external_ranges_keep_their_coordinates_in_dependency_walks() {
        assert_eq!(
            refs("A1+SUM('[1]Other sheet'!$B$2:$C$3)"),
            ["A1", "[1]Other sheet!B2:C3"]
        );
        assert!(is_indexed_workbook_reference("[1]Source!A1"));
        assert!(!is_indexed_workbook_reference("SUM([1]Source!A1)"));
        assert!(!is_indexed_workbook_reference(r#""[1]Source!A1""#));
        assert!(!is_indexed_workbook_reference("T[2024]"));
    }

    #[test]
    fn walks_nested_expressions() {
        assert_eq!(refs("IF(A1>0, B1, -C1%)"), vec!["A1", "B1", "C1"]);
    }

    /// the anchor gives coordinates, never a value, so the only cells an
    /// OFFSET reads are the ones in the rectangle it resolves to.
    #[test]
    fn static_offset_reads_its_target_and_not_its_anchor() {
        assert_eq!(refs("OFFSET(A1, 1, 1)"), vec!["B2"]);
        assert_eq!(refs("SUM(OFFSET($A$1, 1, 0, 3, 2))"), vec!["A2:B4"]);
        assert_eq!(refs("OFFSET(C3, -2, -2)"), vec!["A1"]);
        assert_eq!(refs("SUM(OFFSET(A5, 0, 0, -3, 1))"), vec!["A3:A5"]);
        assert_eq!(refs("ROWS(OFFSET(E1:F4, 1, 0))"), vec!["E2:F5"]);
        assert_eq!(refs("OFFSET(Sheet2!A1, 1, 0)"), vec!["Sheet2!A2"]);
    }

    #[test]
    fn offset_without_a_target_reads_only_its_computed_arguments() {
        assert_eq!(refs("OFFSET(A1, B1, 0)"), vec!["B1"]);
        assert!(refs("OFFSET(A1, ROW(), 0)").is_empty());
        assert!(refs("OFFSET(A1, -1, 0)").is_empty());
        assert!(refs("OFFSET(A1, 0, 0, 0, 1)").is_empty());
    }

    #[test]
    fn offset_separates_dynamic_arguments_from_a_static_ref_error() {
        assert!(offset_target(&args("OFFSET(A1, B1, 0)")).is_none());
        assert!(offset_target(&args("OFFSET(Named, 1, 0)")).is_none());
        assert_eq!(offset_target(&args("OFFSET(A1, -1, 0)")), Some(None));
        assert_eq!(offset_target(&args("OFFSET(A1, 0, 0, 0, 1)")), Some(None));
        assert_eq!(offset_target(&args("OFFSET(A1, 1)")), Some(None));
        assert!(offset_target(&args("OFFSET(A1, 1, 1)")).is_some_and(|t| t.is_some()));
    }
}
