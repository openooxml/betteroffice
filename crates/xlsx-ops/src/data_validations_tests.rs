use super::*;
use crate::{apply, apply_ops};
use xlsx_model::{DefinedName, Sheet};

fn range(text: &str) -> CellRange {
    CellRange::parse_a1(text).unwrap()
}

fn book() -> Workbook {
    Workbook {
        sheets: vec![Sheet::new("Form"), Sheet::new("Lists")],
        ..Workbook::default()
    }
}

fn list(formula: &str) -> DataValidationRule {
    DataValidationRule {
        formula1: Some(formula.into()),
        ..DataValidationRule::new(DataValidationType::List)
    }
}

fn typed(values: &[&str]) -> DataValidationRule {
    DataValidationRule {
        values: values.iter().map(|value| (*value).into()).collect(),
        ..DataValidationRule::new(DataValidationType::List)
    }
}

fn custom(formula: &str) -> DataValidationRule {
    DataValidationRule {
        formula1: Some(formula.into()),
        ..DataValidationRule::new(DataValidationType::Custom)
    }
}

fn compare(
    kind: DataValidationType,
    operator: DataValidationOperator,
    bounds: &[&str],
) -> DataValidationRule {
    DataValidationRule {
        operator: Some(operator),
        formula1: bounds.first().map(|bound| (*bound).into()),
        formula2: bounds.get(1).map(|bound| (*bound).into()),
        ..DataValidationRule::new(kind)
    }
}

fn add(at: &str, rule: DataValidationRule) -> Op {
    Op::AddDataValidation {
        sheet: SheetId(0),
        range: range(at),
        rule,
    }
}

fn refusal(rule: DataValidationRule) -> String {
    let mut wb = book();
    let before = wb.clone();
    let error = apply(&mut wb, &add("A1:A9", rule)).unwrap_err();
    assert_eq!(wb, before);
    error.to_string()
}

/// Applies `op`, undoes and redoes it, and returns the edits it leaves.
fn round_trip(wb: &mut Workbook, op: &Op) -> Vec<(String, Option<String>)> {
    let before = wb.clone();
    let inverse = apply(wb, op).unwrap();
    let after = wb.clone();
    let redo = apply_ops(wb, &inverse.0).unwrap();
    assert_eq!(*wb, before);
    apply_ops(wb, &redo).unwrap();
    assert_eq!(*wb, after);
    edits(wb, 0)
}

fn edits(wb: &Workbook, sheet: usize) -> Vec<(String, Option<String>)> {
    wb.sheets[sheet]
        .data_validation_edits
        .iter()
        .map(|edit| {
            (
                edit.range.to_a1(),
                edit.rule.as_ref().map(|rule| {
                    rule.formula1
                        .clone()
                        .unwrap_or_else(|| rule.values.join("|"))
                }),
            )
        })
        .collect()
}

#[test]
fn rules_are_added_changed_and_removed() {
    let mut wb = book();
    assert_eq!(
        round_trip(&mut wb, &add("A1:A9", typed(&["Yes", " No "]))),
        [("A1:A9".into(), Some("Yes|No".into()))]
    );
    assert_eq!(
        round_trip(&mut wb, &add("$A$3:A4", list("=Lists!$A$1:$A$3"))),
        [
            ("A1:A2".into(), Some("Yes|No".into())),
            ("A5:A9".into(), Some("Yes|No".into())),
            ("A3:A4".into(), Some("Lists!$A$1:$A$3".into())),
        ]
    );
    let remove = Op::RemoveDataValidation {
        sheet: SheetId(0),
        range: range("A3:B5"),
    };
    assert_eq!(
        round_trip(&mut wb, &remove),
        [
            ("A1:A2".into(), Some("Yes|No".into())),
            ("A6:A9".into(), Some("Yes|No".into())),
            ("A3:B5".into(), None),
        ]
    );
    assert_eq!(
        round_trip(&mut wb, &add("A1:B9", typed(&["Maybe"]))),
        [("A1:B9".into(), Some("Maybe".into()))]
    );
}

#[test]
fn a_quoted_list_is_a_typed_one() {
    let mut wb = book();
    apply(&mut wb, &add("A1", list("\"a, b\"\"c\""))).unwrap();
    let rule = wb.sheets[0].data_validation_edits[0].rule.clone().unwrap();
    assert_eq!(rule, typed(&["a", "b\"c"]));
    assert_eq!(
        authored_data_validation(&wb, SheetId(0), &rule).unwrap(),
        rule
    );
}

#[test]
fn only_a_date_rule_takes_digits_for_a_mistyped_date() {
    use DataValidationOperator::Equal;
    use DataValidationType::{Date, Decimal, TextLength, Time, Whole};
    for (kind, formula) in [
        (Decimal, "=100/2/5"),
        (Whole, "20-5-3"),
        (TextLength, "100/2/5"),
        (Time, "1/24/60"),
    ] {
        let mut wb = book();
        assert_eq!(
            round_trip(&mut wb, &add("A1", compare(kind, Equal, &[formula]))),
            [("A1".into(), Some(formula.trim_start_matches('=').into()))]
        );
    }
    for formula in ["2026-01-31", "31/1/2026"] {
        let refused = refusal(compare(Date, Equal, &[formula]));
        assert!(refused.contains("not a date"), "{refused}");
    }
}

#[test]
fn rules_excel_would_not_take_are_refused_whole() {
    use DataValidationOperator::{Between, Equal};
    use DataValidationType::{Any, Custom, Date, Decimal, List, TextLength, Time, Whole};
    let long = "x".repeat(256);
    for (rule, message) in [
        (DataValidationRule::new(List), "needs either values"),
        (typed(&["a,b"]), "comma"),
        (typed(&["a", " "]), "cannot be empty"),
        (typed(&[&long]), "at most 255"),
        (list("a,b"), "give typed list entries as values"),
        (list("Lists!A1:B3"), "one row or one column"),
        (list("Nowhere!A1:A3"), "does not exist"),
        (list("[1]Lists!A1:A3"), "to another workbook"),
        (list("'[1]Lists'!A1:A3"), "to another workbook"),
        (custom("SUM(A1,[1]Lists!A1)>0"), "to another workbook"),
        (list("Colours"), "the name Colours"),
        (list("5"), "a list reads"),
        (custom("{1,2}"), "array constant"),
        (custom("SUM(Table1[A])"), "cannot name a table"),
        (custom(&format!("A1=\"{long}\"")), "at most 255"),
        (DataValidationRule::new(Custom), "needs formula1"),
        (
            DataValidationRule {
                formula1: Some("1".into()),
                ..DataValidationRule::new(Any)
            },
            "no formula",
        ),
        (
            DataValidationRule {
                formula1: Some("1".into()),
                ..DataValidationRule::new(Whole)
            },
            "needs an operator",
        ),
        (compare(Whole, Between, &["1"]), "need formula2"),
        (compare(Whole, Equal, &["1", "2"]), "take formula2"),
        (compare(Whole, Between, &["5", "2"]), "larger than"),
        (compare(Whole, Equal, &["1.5"]), "whole numbers"),
        (compare(TextLength, Equal, &["-1"]), "cannot compare"),
        (
            compare(Decimal, Equal, &["\"a\""]),
            "compares with a number",
        ),
        (compare(Decimal, Equal, &["B1:B2"]), "one value"),
        (
            compare(Date, Equal, &["2026-01-31"]),
            "DATE(year,month,day)",
        ),
        (compare(Time, Equal, &["9"]), "TIME(hour,minute,second)"),
        (
            DataValidationRule {
                prompt_title: Some("x".repeat(33)),
                ..typed(&["a"])
            },
            "at most 32",
        ),
        (
            DataValidationRule {
                error: Some(long.clone()),
                ..typed(&["a"])
            },
            "at most 255",
        ),
        (
            DataValidationRule {
                prompt: Some("a\u{1}".into()),
                ..typed(&["a"])
            },
            "control",
        ),
    ] {
        let refused = refusal(rule);
        assert!(refused.contains(message), "{refused:?} lacks {message:?}");
    }
    let mut wb = book();
    for (sheet, at) in [(2, "A1"), (0, "A1")] {
        let mut at = range(at);
        if sheet == 0 {
            at.end.row = MAX_ROWS;
        }
        let op = Op::RemoveDataValidation {
            sheet: SheetId(sheet),
            range: at,
        };
        assert!(apply(&mut wb, &op).is_err());
    }
    assert_eq!(wb, book());
}

#[test]
fn a_list_reads_a_name_a_function_or_a_whole_column() {
    let mut wb = book();
    wb.defined_names.push(DefinedName {
        name: "Colours".into(),
        formula: "Lists!$A$1:$A$3".into(),
        local_sheet: None,
        hidden: false,
    });
    for source in ["=colours", "INDIRECT(A1)", "Lists!$A:$A", "$1:$1", "B1"] {
        apply(&mut wb, &add("A1", list(source))).unwrap();
    }
}

#[test]
fn edits_follow_rows_and_columns() {
    let start = || {
        let mut wb = book();
        apply(&mut wb, &add("B3:B6", custom("$A$3+C3>D$9"))).unwrap();
        apply(
            &mut wb,
            &Op::AddDataValidation {
                sheet: SheetId(1),
                range: range("A1"),
                rule: list("Form!$B$3:$B$6"),
            },
        )
        .unwrap();
        wb
    };
    for (op, on_form, on_lists) in [
        (
            Op::InsertRows {
                sheet: SheetId(0),
                at: 4,
                count: 2,
            },
            Some(("B3:B8", "$A$3+C3>D$11")),
            "Form!$B$3:$B$8",
        ),
        (
            Op::InsertCols {
                sheet: SheetId(0),
                at: 0,
                count: 1,
            },
            Some(("C3:C6", "$B$3+D3>E$9")),
            "Form!$C$3:$C$6",
        ),
        (
            Op::DeleteRows {
                sheet: SheetId(0),
                at: 1,
                count: 3,
            },
            Some(("B2:B3", "#REF!+C2>D$6")),
            "Form!$B$2:$B$3",
        ),
        (
            Op::DeleteRows {
                sheet: SheetId(0),
                at: 5,
                count: 1,
            },
            Some(("B3:B5", "$A$3+C3>D$8")),
            "Form!$B$3:$B$5",
        ),
        (
            Op::DeleteCols {
                sheet: SheetId(0),
                at: 1,
                count: 1,
            },
            None,
            "#REF!",
        ),
    ] {
        let mut wb = start();
        let left = round_trip(&mut wb, &op);
        let expected = on_form
            .map(|(at, formula)| (at.to_owned(), Some(formula.to_owned())))
            .into_iter()
            .collect::<Vec<_>>();
        assert_eq!(left, expected, "{op:?}");
        assert_eq!(edits(&wb, 1)[0].1.as_deref(), Some(on_lists), "{op:?}");
    }
}

/// A rule reads its references from a cell it still has, so a row only the others named may go.
#[test]
fn cells_taken_from_a_rule_do_not_cost_the_others_a_reference() {
    let sheet = SheetId(0);
    let mut wb = book();
    apply(&mut wb, &add("B1:B2", custom("A3>0"))).unwrap();
    let clear = Op::RemoveDataValidation {
        sheet,
        range: range("B1"),
    };
    assert_eq!(
        round_trip(&mut wb, &clear),
        [("B2".into(), Some("A4>0".into())), ("B1".into(), None)]
    );
    let (at, count) = (2, 1);
    assert_eq!(
        round_trip(&mut wb, &Op::DeleteRows { sheet, at, count }),
        [("B2".into(), Some("A3>0".into())), ("B1".into(), None)]
    );
}

/// What is held of the file's rules says nothing of its own cell and goes with no row.
#[test]
fn a_rule_of_the_file_is_taken_over_as_its_first_cells_read_it() {
    let sheet = SheetId(0);
    let mut wb = book();
    let ranges = [range("C1"), range("A2:C2")];
    let taken = taken_over("Form", 4, &ranges, &custom("B1>0")).unwrap();
    let op = data_validation_op(&wb, sheet, range("A1:C1"), None, taken).unwrap();
    let held = [("A1".into(), None), ("A2:C2".into(), Some("B2>0".into()))];
    assert_eq!(round_trip(&mut wb, &op), held);
    assert!(
        wb.sheets[0]
            .data_validation_edits
            .iter()
            .all(|edit| edit.source == Some(4))
    );
    let (at, count) = (0, 2);
    assert_eq!(
        round_trip(&mut wb, &Op::DeleteRows { sheet, at, count }),
        [("A1".into(), None)]
    );
    let straddles = taken_over("Form", 0, &ranges, &custom("SUM(XFB1:XFD1)>0"));
    assert!(straddles.unwrap_err().to_string().contains("'Form'"));
}

#[test]
fn a_whole_column_stays_whole() {
    let mut wb = book();
    apply(&mut wb, &add("A2:A1048576", typed(&["a"]))).unwrap();
    let op = Op::InsertRows {
        sheet: SheetId(0),
        at: 4,
        count: 2,
    };
    assert_eq!(round_trip(&mut wb, &op)[0].0, "A2:A1048576");
}

#[test]
fn a_track_move_keeps_or_splits_a_span() {
    assert_eq!(
        moved((2, 5), 0, 1, 9)
            .unwrap()
            .map(|s| (s.first, s.last, s.anchor)),
        Some((1, 4, 2))
    );
    assert_eq!(
        moved((2, 5), 2, 4, 9)
            .unwrap()
            .map(|s| (s.first, s.last, s.anchor)),
        Some((5, 8, 2))
    );
    assert_eq!(
        moved((2, 5), 4, 2, 2)
            .unwrap()
            .map(|s| (s.first, s.last, s.anchor)),
        Some((2, 5, 4))
    );
    assert!(moved((2, 5), 3, 1, 9).is_err());
}

#[test]
fn edits_follow_sheet_renames_and_removals() {
    let mut wb = book();
    apply(&mut wb, &add("A1", list("Lists!$A$1:$A$3"))).unwrap();
    let rename = Op::RenameSheet {
        sheet: SheetId(1),
        name: "My lists".into(),
    };
    assert_eq!(
        round_trip(&mut wb, &rename),
        [("A1".into(), Some("'My lists'!$A$1:$A$3".into()))]
    );
    let left = round_trip(&mut wb, &Op::RemoveSheet { index: 1 });
    assert!(left[0].1.as_ref().unwrap().contains("#REF!"), "{left:?}");
    apply(
        &mut wb,
        &Op::AddSheet {
            index: 1,
            name: "Other".into(),
        },
    )
    .unwrap();
    round_trip(&mut wb, &Op::RemoveSheet { index: 0 });
    assert!(wb.sheets[0].data_validation_edits.is_empty());
}
