use xlsx_calc::rebuild_and_recalc_all;
use xlsx_model::{Cell, CellRange, CellRef, CellValue, Sheet, Workbook};

const A: f64 = 30965.770000000004;
const B: f64 = 30965.77;

fn workbook(numbers: &[(&str, f64)], formulas: &[(&str, &str)]) -> Workbook {
    let mut sheet = Sheet::new("Sheet1");
    for &(address, value) in numbers {
        sheet.set_cell(
            CellRef::parse_a1(address).unwrap(),
            Cell {
                value: CellValue::Number { value },
                ..Cell::default()
            },
        );
    }
    for &(address, formula) in formulas {
        sheet.set_cell(
            CellRef::parse_a1(address).unwrap(),
            Cell {
                formula: Some(formula.into()),
                ..Cell::default()
            },
        );
    }
    Workbook {
        sheets: vec![sheet],
        ..Workbook::default()
    }
}

fn value<'a>(book: &'a Workbook, address: &str) -> &'a CellValue {
    &book.sheets[0]
        .cell(CellRef::parse_a1(address).unwrap())
        .unwrap()
        .value
}

fn assert_number(book: &Workbook, address: &str, expected: f64) {
    let CellValue::Number { value } = value(book, address) else {
        panic!("expected a number at {address}");
    };
    assert_eq!(value.to_bits(), expected.to_bits(), "{address}");
}

#[test]
fn adjusts_subtraction_with_or_without_parentheses() {
    let mut book = workbook(
        &[("A1", A), ("B1", B)],
        &[("C1", "A1-B1"), ("C2", "(A1-B1)")],
    );
    rebuild_and_recalc_all(&mut book, None);
    assert_number(&book, "C1", 0.0);
    assert_number(&book, "C2", 0.0);
}

#[test]
fn dependents_read_the_adjusted_value() {
    let mut book = workbook(
        &[("A1", A), ("B1", B)],
        &[("C1", "A1-B1"), ("D1", "C1=0"), ("E1", "C1*1E12")],
    );
    rebuild_and_recalc_all(&mut book, None);
    assert_eq!(value(&book, "D1"), &CellValue::Bool { value: true });
    assert_number(&book, "E1", 0.0);
}

#[test]
fn adjusts_subtraction_with_a_function_operand() {
    let mut book = workbook(
        &[("A1", 0.3), ("B1", 0.1), ("B2", 0.2)],
        &[("C1", "A1-SUM(B1:B2)")],
    );
    rebuild_and_recalc_all(&mut book, None);
    assert_number(&book, "C1", 0.0);
}

#[test]
fn adjusts_addition() {
    let mut book = workbook(
        &[("A1", 0.30000000000000004), ("B1", -0.3)],
        &[("C1", "A1+B1")],
    );
    rebuild_and_recalc_all(&mut book, None);
    assert_number(&book, "C1", 0.0);
}

#[test]
fn adjusts_at_the_threshold_after_coercion() {
    let mut book = workbook(&[], &[("C1", "\"0.9999999999999991\"-1")]);
    rebuild_and_recalc_all(&mut book, None);
    assert_number(&book, "C1", 0.0);
}

#[test]
fn preserves_nested_arithmetic_and_array_results() {
    let mut book = workbook(
        &[("A1", A), ("B1", B)],
        &[
            ("C1", "(43.1-43.2)+1"),
            ("C2", "(A1-B1)*2"),
            ("C3", "SUM(A1-B1)"),
            ("C4", "-(A1-B1)"),
            ("C5", "A1-B1"),
        ],
    );
    let anchor = CellRef::parse_a1("C5").unwrap();
    book.sheets[0].set_array_formula(anchor, CellRange::new(anchor, anchor));
    rebuild_and_recalc_all(&mut book, None);
    assert_number(&book, "C1", (43.1_f64 - 43.2_f64) + 1.0);
    assert_number(&book, "C2", 2.0 * (A - B));
    assert_number(&book, "C3", A - B);
    assert_number(&book, "C4", -(A - B));
    assert_number(&book, "C5", A - B);
}

#[test]
fn preserves_results_outside_the_relative_threshold() {
    let mut book = workbook(
        &[
            ("A1", 1E-20),
            ("B1", 0.0),
            ("A2", 1.0),
            ("B2", 0.9999999999990905),
        ],
        &[("C1", "A1-B1"), ("C2", "A2-B2")],
    );
    rebuild_and_recalc_all(&mut book, None);
    assert_number(&book, "C1", 1E-20);
    assert_number(&book, "C2", 2.0_f64.powi(-40));
}
