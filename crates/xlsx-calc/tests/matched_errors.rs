//! an error in a cell that matches comes through the conditional totals; one
//! in a cell that does not match stays out. the rule follows results Excel stored.

use xlsx_calc::rebuild_and_recalc_all;
use xlsx_model::{Cell, CellRef, CellValue, ErrorValue, Sheet, Workbook};

fn eval(formula: &str) -> CellValue {
    let mut sheet = Sheet::new("Sheet1");
    let cells = [
        ("A1", "10"),
        ("A2", "NA()"),
        ("A3", "1/0"),
        ("A4", "\"text\""),
        ("A5", "7"),
        ("B1", "\"red\""),
        ("B2", "\"blue\""),
        ("B3", "\"green\""),
        ("B4", "\"red\""),
        ("B5", "\"blue sky\""),
        ("C1", "2"),
        ("C2", "NA()"),
        ("C3", "4"),
        ("C4", "\"text\""),
        ("C5", "6"),
        ("D1", "100"),
        ("D2", "200"),
        ("D3", "300"),
        ("D4", "400"),
        ("D5", "500"),
        ("Z1", formula),
    ];
    for (at, formula) in cells {
        let cell = Cell {
            formula: Some(formula.into()),
            ..Cell::default()
        };
        sheet.set_cell(CellRef::parse_a1(at).unwrap(), cell);
    }
    let mut book = Workbook {
        sheets: vec![sheet],
        ..Workbook::default()
    };
    rebuild_and_recalc_all(&mut book, None);
    let at = CellRef::parse_a1("Z1").unwrap();
    book.sheets[0].cell(at).unwrap().value.clone()
}

/// each function over `criteria` on column B, with column A as its values.
fn all(criteria: &str, want: impl Fn(&str) -> CellValue) {
    for (name, formula) in [
        ("sum", format!("SUMIF(B1:B5,{criteria},A1:A5)")),
        ("sum", format!("SUMIFS(A1:A5,B1:B5,{criteria})")),
        ("sum", format!("SUMIFS(A:A,B:B,{criteria})")),
        ("average", format!("AVERAGEIF(B1:B5,{criteria},A1:A5)")),
        ("average", format!("AVERAGEIFS(A1:A5,B1:B5,{criteria})")),
        ("most", format!("MAXIFS(A1:A5,B1:B5,{criteria})")),
        ("least", format!("MINIFS(A1:A5,B1:B5,{criteria})")),
    ] {
        assert_eq!(eval(&formula), want(name), "{formula}");
    }
}

#[test]
fn an_error_in_a_match_comes_through() {
    let error = |value| move |_: &str| CellValue::Error { value };
    all("\"blue\"", error(ErrorValue::NA));
    all("\"blue*\"", error(ErrorValue::NA));
    all("\"green\"", error(ErrorValue::Div0));
    all("\"*\"", error(ErrorValue::NA));
}

/// a criterion that names an error compares with it, so the usual way to add
/// up past failed lookups keeps its total.
#[test]
fn a_criterion_that_names_an_error_picks_or_skips_it() {
    for (formula, want) in [
        ("SUMIF(C1:C5,\"<>#N/A\")", 12.0),
        ("SUMIF(C1:C5,\"<>#n/a\")", 12.0),
        ("SUMIF(C:C,\"<>#N/A\")", 12.0),
        ("SUMIFS(C1:C5,C1:C5,\"<>#N/A\")", 12.0),
        ("AVERAGEIF(C1:C5,\"<>#N/A\")", 4.0),
        ("AVERAGEIFS(C1:C5,C1:C5,\"<>#N/A\")", 4.0),
        ("MAXIFS(C1:C5,C1:C5,\"<>#N/A\")", 6.0),
        ("SUMIFS(A1:A5,A1:A5,\"<>#N/A\",A1:A5,\"<>#DIV/0!\")", 17.0),
        ("SUMIFS(D1:D5,A1:A5,\"<>#N/A\",B1:B5,\"red\")", 500.0),
        ("SUMIFS(D1:D5,B1:B5,\"blue*\",A1:A5,\"#N/A\")", 200.0),
        ("SUMIF(A1:A5,\"#N/A\",D1:D5)", 200.0),
        ("SUMIF(A1:A5,NA(),D1:D5)", 200.0),
        ("SUMIF(A1:A5,\"=#DIV/0!\",D1:D5)", 300.0),
        ("SUMIF(A1:A5,\"<>#N/A\",D1:D5)", 1300.0),
        ("SUMIF(A1:A5,\">0\",D1:D5)", 600.0),
        ("SUMIF(A1:A5,\"<>\",D1:D5)", 1500.0),
        ("COUNTIF(A1:A5,\"#N/A\")", 1.0),
        ("COUNTIF(A1:A5,A3)", 1.0),
        ("COUNTIF(A1:A5,\"<>#N/A\")", 4.0),
        ("COUNTIF(A:A,\"#N/A\")", 1.0),
        ("COUNTIF(A:A,\"<>#N/A\")", 1_048_575.0),
        ("COUNTIF(A1:A5,\"#REF!\")", 0.0),
        ("COUNTIFS(A1:A5,\"<>#N/A\",A1:A5,\"<>#DIV/0!\")", 3.0),
        ("COUNTIF(A1:A5,\"<>\")", 5.0),
        ("COUNTIF(A1:A5,\">0\")", 2.0),
    ] {
        assert_eq!(
            eval(formula),
            CellValue::Number { value: want },
            "{formula}"
        );
    }
    let error = |value| CellValue::Error { value };
    for (formula, want) in [
        ("SUMIF(A1:A5,\"<>#N/A\")", ErrorValue::Div0),
        ("SUMIF(A1:A5,\"#N/A\")", ErrorValue::NA),
        ("AVERAGEIF(A1:A5,\"#N/A\")", ErrorValue::NA),
        ("SUMIF(A1:A5,\"<>\")", ErrorValue::NA),
    ] {
        assert_eq!(eval(formula), error(want), "{formula}");
    }
}

#[test]
fn an_error_beside_the_matches_stays_out() {
    all("\"red\"", |_| CellValue::Number { value: 10.0 });
    all("\"blue sky\"", |_| CellValue::Number { value: 7.0 });
    for (formula, want) in [
        ("SUMIF(A1:A5,\">0\")", 17.0),
        ("COUNTIF(B1:B5,\"blue\")", 1.0),
        ("SUMIFS(A1:A5,B1:B5,\"none\")", 0.0),
    ] {
        assert_eq!(
            eval(formula),
            CellValue::Number { value: want },
            "{formula}"
        );
    }
}
