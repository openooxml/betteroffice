//! which kind of cell a criterion of the *IF and *IFS functions finds. the
//! first six rows are what excel gives, the others follow the same rules.

use xlsx_calc::rebuild_and_recalc_all;
use xlsx_model::{Cell, CellRef, CellValue, Sheet, Workbook};

fn number(value: f64) -> CellValue {
    CellValue::Number { value }
}

fn text(value: &str) -> CellValue {
    CellValue::Text {
        value: value.into(),
    }
}

/// `formula` in H31 beside: A 1, TRUE, 0, the text TRUE; C three dates; D an
/// empty text, x and nothing; E nothing; F two codes and a number as text.
fn eval(formula: &str) -> CellValue {
    let mut sheet = Sheet::new("S");
    let mut put = |a1: &str, value, formula: Option<&str>| {
        sheet.set_cell(
            CellRef::parse_a1(a1).unwrap(),
            Cell {
                value,
                formula: formula.map(str::to_owned),
                ..Cell::default()
            },
        );
    };
    for (a1, value) in [
        ("A1", number(1.0)),
        ("A2", CellValue::Bool { value: true }),
        ("A3", number(0.0)),
        ("A4", text("TRUE")),
        ("C1", number(45_108.0)),
        ("C2", number(45_138.0)),
        ("C3", number(45_170.0)),
        ("D1", text("")),
        ("D2", text("x")),
        ("F1", text("1-2-2003")),
        ("F2", text("3-4")),
        ("F3", text("8")),
    ] {
        put(a1, value, None);
    }
    put("H31", CellValue::Empty, Some(formula));
    let mut book = Workbook {
        sheets: vec![sheet],
        ..Workbook::default()
    };
    rebuild_and_recalc_all(&mut book, None);
    let at = CellRef::parse_a1("H31").unwrap();
    book.sheets[0].cell(at).unwrap().value.clone()
}

#[test]
fn criteria_find_the_kinds_of_cells_excel_finds() {
    for (formula, expected) in [
        ("COUNTIF(A1:A4,1)", 1.0),
        ("COUNTIF(A1:A4,TRUE)", 1.0),
        ("COUNTIF(A1:A4,\">0\")", 1.0),
        ("COUNTIF(D1:D3,\"\")", 2.0),
        ("COUNTIF(C1:C3,\">=7/31/2023\")", 2.0),
        ("SUMIF(E1:E3,\">=\",C1:C3)", 0.0),
        ("COUNTIFS(A1:A4,\">=0\",A1:A4,\"<>1\")", 1.0),
        ("SUMIFS(C1:C2,A1:A2,1)", 45_108.0),
        ("COUNTIF(C1:C3,\"7/31/2023\")", 1.0),
        ("COUNTIF(C1:C3,\"<>7/31/2023\")", 2.0),
        ("COUNTIF(F1:F3,\"<>8\")", 3.0),
        ("COUNTIF(F1:F3,\"=8\")", 1.0),
        ("COUNTIF(F1:F3,\">0\")", 0.0),
        ("COUNTIF(F1:F3,\">\")", 0.0),
        ("COUNTIF(D1:D3,\">=\")", 0.0),
        ("COUNTIF(D1:D3,\"<=\")", 0.0),
        ("COUNTIF(A1:A4,\"<>TRUE\")", 3.0),
        ("COUNTIF(A1:A4,\">=\")", 0.0),
    ] {
        assert_eq!(eval(formula), number(expected), "{formula}");
    }
}

/// one separator between the parts of a date, and nothing around them.
#[test]
fn a_criterion_is_a_date_only_when_it_is_written_as_one() {
    for (criterion, expected) in [
        ("2023-07-01", 1.0),
        ("7/1/2023", 1.0),
        ("July 1, 2023", 1.0),
        ("1-Jul-2023", 1.0),
        ("2023--07--01", 0.0),
        ("7//1/2023", 0.0),
        ("-7/1/2023", 0.0),
        ("7/1/2023-", 0.0),
        ("7-/1/2023", 0.0),
        ("2023Jul1", 0.0),
    ] {
        for formula in [
            format!("COUNTIF(C1:C3,\"{criterion}\")"),
            format!("COUNTIFS(C1:C3,\"={criterion}\")"),
            format!("SUMIF(C1:C3,\"{criterion}\",C1:C3)/45108"),
        ] {
            assert_eq!(eval(&formula), number(expected), "{formula}");
        }
    }
}

/// a text that reads as a date finds itself, and one without a year stays a
/// text, so it needs no clock.
#[test]
fn a_criterion_that_reads_as_a_date_finds_the_same_text() {
    for (formula, expected) in [
        ("COUNTIF(F1:F3,\"1-2-2003\")", 1.0),
        ("COUNTIF(F1:F3,\"<>1-2-2003\")", 2.0),
        ("COUNTIF(F1:F3,F1)", 1.0),
        ("COUNTIF(F1:F3,\"3-4\")", 1.0),
        ("COUNTIF(F1:F3,\">1/1/2003\")", 0.0),
        ("COUNTIF(F2:F3,\">1.1.2003\")", 2.0),
        ("COUNTIF(F1:F3,8)", 1.0),
        ("COUNTIF(F1:F3,\"8\")", 1.0),
        ("COUNTIF(D1:D3,\"=\")", 1.0),
        ("COUNTIF(D1:D3,\"<>\")", 2.0),
    ] {
        assert_eq!(eval(formula), number(expected), "{formula}");
    }
}
