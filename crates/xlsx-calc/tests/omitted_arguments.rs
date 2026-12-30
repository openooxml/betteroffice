//! an argument left out of a call. the expected values are what excel stored
//! for these calls.

use std::f64::consts::FRAC_1_SQRT_2;

use xlsx_calc::rebuild_and_recalc_all;
use xlsx_model::{Cell, CellRef, CellValue, Sheet, Workbook};

fn eval(formula: &str) -> CellValue {
    let at = CellRef::parse_a1("H1").unwrap();
    let mut sheet = Sheet::new("S");
    sheet.set_cell(
        at,
        Cell {
            formula: Some(formula.into()),
            ..Cell::default()
        },
    );
    let mut book = Workbook {
        sheets: vec![sheet],
        ..Workbook::default()
    };
    rebuild_and_recalc_all(&mut book, None);
    book.sheets[0].cell(at).unwrap().value.clone()
}

fn close(cases: &[(&str, f64)]) {
    for (formula, want) in cases {
        match eval(formula) {
            CellValue::Number { value } => {
                assert!((value - want).abs() < 1e-12, "{formula}: {value} vs {want}");
            }
            other => panic!("{formula}: expected {want}, got {other:?}"),
        }
    }
}

#[test]
fn an_omitted_argument_is_a_zero_among_numbers() {
    close(&[
        ("AVERAGE(1,)", 0.5),
        ("AVERAGEA(1,)", 0.5),
        ("MIN(5,)", 0.0),
        ("MIN(1,,2)", 0.0),
        ("MINA(1,)", 0.0),
        ("MAX(,-1)", 0.0),
        ("COUNT(1,)", 2.0),
        ("COUNTA(5,,10)", 3.0),
        ("MEDIAN(1,2,3,,)", 1.0),
        ("MEDIAN(,)", 0.0),
        ("DEVSQ(1,,3)", 4.666_666_666_666_667),
        ("AVEDEV(1,)", 0.5),
        ("STDEV.S(1,)", FRAC_1_SQRT_2),
        ("STDEV.P(1,)", 0.5),
        ("VAR.S(1,)", 0.5),
        ("VAR.P(1,)", 0.25),
        ("STDEVA(1,)", FRAC_1_SQRT_2),
        ("VARPA(1,)", 0.25),
        ("SKEW(3,,TRUE,-3)", -0.56),
        ("KURT(3,,TRUE,-3)", 0.928_000_000_000_004_4),
        ("PRODUCT(1,)", 1.0),
    ]);
}
