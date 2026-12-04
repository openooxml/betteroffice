use xlsx_calc::{EvalContext, evaluate, parse_formula, rebuild_and_recalc_all, recalc_after};
use xlsx_model::{Cell, CellRange, CellRef, CellValue, DefinedName, Sheet, SheetId, Workbook};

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
fn adjusts_subtraction_only_without_enclosing_parentheses() {
    let mut book = workbook(
        &[("A1", A), ("B1", B)],
        &[
            ("C1", "=A1-B1"),
            ("C2", "=(A1-B1)"),
            ("C3", "=(0.5-0.4-0.1)"),
            ("C4", "=(A1)-(B1)"),
            ("C5", "=((A1-B1))"),
            ("C6", "=(A1-N(\")\")-B1)"),
        ],
    );
    rebuild_and_recalc_all(&mut book, None);
    assert_number(&book, "C1", 0.0);
    assert_number(&book, "C2", A - B);
    assert_number(&book, "C3", 0.5_f64 - 0.4 - 0.1);
    assert_number(&book, "C4", 0.0);
    assert_number(&book, "C5", A - B);
    assert_number(&book, "C6", A - B);
}

#[test]
fn handles_parentheses_in_quoted_sheet_names() {
    let mut book = workbook(
        &[("A1", A), ("B1", B)],
        &[
            ("C1", "=('Data (1)'!A1-'Data (1)'!B1)"),
            ("C2", "='Data (1)'!A1-'Data (1)'!B1"),
        ],
    );
    book.sheets[0].name = "Data (1)".into();
    rebuild_and_recalc_all(&mut book, None);
    assert_number(&book, "C1", A - B);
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
    let mut book = workbook(
        &[],
        &[
            ("C1", "\"0.9999999999999991\"-1"),
            ("C2", "\"0.999999999999999\"-1"),
        ],
    );
    rebuild_and_recalc_all(&mut book, None);
    assert_number(&book, "C1", 0.0);
    assert_number(&book, "C2", 0.999999999999999_f64 - 1.0);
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

#[test]
fn adjusts_subtraction_on_incremental_recalculation() {
    let mut book = workbook(&[("A1", B + 1.0), ("B1", B)], &[("C1", "A1-B1")]);
    let (mut graph, _) = rebuild_and_recalc_all(&mut book, None);
    assert_number(&book, "C1", 1.0);

    let input = CellRef::parse_a1("A1").unwrap();
    book.sheets[0].cell_mut(input).unwrap().value = CellValue::Number { value: A };
    recalc_after(&mut book, &mut graph, &[(SheetId(0), input)], None);
    assert_number(&book, "C1", 0.0);
}

#[test]
fn preserves_subtraction_in_a_defined_name() {
    let mut book = workbook(&[("A1", A), ("B1", B)], &[("C1", "MyName*1")]);
    book.defined_names.push(DefinedName {
        name: "MyName".into(),
        formula: "A1-B1".into(),
        local_sheet: None,
        hidden: false,
    });
    rebuild_and_recalc_all(&mut book, None);
    assert_number(&book, "C1", A - B);
}

#[test]
fn preserves_subtraction_in_a_comparison() {
    let mut book = workbook(&[("A1", A), ("B1", B)], &[("C1", "A1-B1=0")]);
    rebuild_and_recalc_all(&mut book, None);
    assert_eq!(value(&book, "C1"), &CellValue::Bool { value: false });
}

#[test]
fn preserves_subtraction_in_expression_evaluation() {
    let book = workbook(&[("A1", A), ("B1", B)], &[]);
    let expr = parse_formula("A1-B1").unwrap();
    let ctx = EvalContext::new(&book, SheetId(0));
    assert_eq!(evaluate(&expr, &ctx), CellValue::Number { value: A - B });
}
