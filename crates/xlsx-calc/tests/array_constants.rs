use xlsx_calc::{
    EvalContext, evaluate_entered_formula, parse_formula, rebuild_and_recalc_all, recalc_after,
};
use xlsx_model::{
    Cell, CellRange, CellRef, CellValue, DefinedName, ErrorValue, Sheet, SheetId, Workbook,
};

fn n(value: f64) -> CellValue {
    CellValue::Number { value }
}

fn e(value: ErrorValue) -> CellValue {
    CellValue::Error { value }
}

/// the value of a formula entered in E9 of a sheet with A1:B2 = 1,2;3,4, a
/// text in A3 and a blank A4.
fn entered(formula: &str) -> CellValue {
    let mut sheet = Sheet::new("Data");
    for (at, value) in [
        ("A1", n(1.0)),
        ("B1", n(2.0)),
        ("A2", n(3.0)),
        ("B2", n(4.0)),
        (
            "A3",
            CellValue::Text {
                value: "text".into(),
            },
        ),
    ] {
        sheet.set_cell(
            CellRef::parse_a1(at).unwrap(),
            Cell {
                value,
                ..Cell::default()
            },
        );
    }
    let mut workbook = Workbook::default();
    workbook.sheets.push(sheet);
    let mut context = EvalContext::new(&workbook, SheetId(0));
    context.cell = Some(CellRef::parse_a1("E9").unwrap());
    evaluate_entered_formula(&parse_formula(formula).unwrap(), &context, formula)
}

#[test]
fn a_call_alone_in_a_cell_reads_its_array_constant_whole() {
    for (formula, expected) in [
        ("MMULT({1,2;3,4},{1;1})", n(3.0)),
        ("MMULT({1,2;3,4},A1:B2)", n(7.0)),
        ("MMULT(A1:B2,{1;-1})", n(-1.0)),
        ("MMULT({1,2;3,4},{1,1})", e(ErrorValue::Value)),
        ("MMULT({1,\"2\"},{1;1})", e(ErrorValue::Value)),
        ("MMULT({1,2},{1;#N/A})", e(ErrorValue::NA)),
        ("MMULT({1,2},A3:A4)", e(ErrorValue::Value)),
        ("MMULT({1,2;3,4},A2)", e(ErrorValue::Value)),
        ("MMULT({1,2;3,4},5)", e(ErrorValue::Value)),
        ("MMULT({2;3},A2)", n(6.0)),
        ("MMULT(A2,{1;2})", e(ErrorValue::Value)),
        ("SERIESSUM(0.5,0,2,{1,1,1})", n(1.3125)),
        ("SERIESSUM(A1/2,0,B1,{1;1;1})", n(1.3125)),
        ("SERIESSUM(2,1,1,{1,TRUE})", e(ErrorValue::Value)),
        ("INDEX({1,2;3,4},2,2)", n(4.0)),
        ("INDEX({1,2;3,4},B1,A1)", n(3.0)),
        ("INDEX({5,6,7},3)", n(7.0)),
        ("INDEX({5;6;7},2)", n(6.0)),
        ("INDEX({5,6,7},2.9)", n(6.0)),
        ("INDEX({1,2;3,4},3,1)", e(ErrorValue::Ref)),
        ("INDEX({1,2;3,4},2,-1)", e(ErrorValue::Value)),
    ] {
        assert_eq!(entered(formula), expected, "{formula}");
    }
}

#[test]
fn a_constant_read_whole_counts_against_the_budget() {
    let mut workbook = Workbook::default();
    workbook.sheets.push(Sheet::new("Data"));
    for (formula, cells) in [
        ("MMULT({1,2;3,4},{1;1})", 6),
        ("SERIESSUM(2,0,1,{1,1,1})", 3),
    ] {
        let context = EvalContext::new(&workbook, SheetId(0));
        let before = context.remaining_cells();
        evaluate_entered_formula(&parse_formula(formula).unwrap(), &context, formula);
        assert_eq!(before - context.remaining_cells(), cells, "{formula}");
    }
}

#[test]
fn other_uses_of_array_constants_stay_as_they_are() {
    for (formula, expected) in [
        ("SUM(MMULT({1,2;3,4},{1;1}))", n(10.0)),
        ("SUM({1,2,3})", n(6.0)),
        ("SUMPRODUCT({1,2,3},{1,1,1})", n(6.0)),
        ("MAX({3,9,4})", n(9.0)),
        ("MMULT(A1:B2,A1:B2)", n(7.0)),
        ("SERIESSUM(0.5,0,1,A1:B1)", n(2.0)),
        ("INDEX(A1:B2,2,2)", n(4.0)),
        ("INDEX({1,2;3,4},0,2)", e(ErrorValue::Value)),
        ("INDEX({1,2;3,4},2)", e(ErrorValue::Value)),
        ("INDEX({1,2;3,4},B1)", e(ErrorValue::Value)),
        ("INDEX({5,6,7},MATCH(4,B1:B2,0))", e(ErrorValue::Value)),
    ] {
        assert_eq!(entered(formula), expected, "{formula}");
    }
}

/// a sheet with 1 in A1 and `formulas`, calculated.
fn calculated(formulas: &[(&str, &str)], array: Option<&str>) -> (Workbook, Vec<CellValue>) {
    let at = |address: &str| CellRef::parse_a1(address).unwrap();
    let mut sheet = Sheet::new("Data");
    let cell = |value, formula: Option<&str>| Cell {
        value,
        formula: formula.map(str::to_owned),
        ..Cell::default()
    };
    sheet.set_cell(at("A1"), cell(n(1.0), None));
    for (address, formula) in formulas {
        sheet.set_cell(at(address), cell(CellValue::Empty, Some(formula)));
    }
    if let Some(range) = array {
        let range = CellRange::parse_a1(range).unwrap();
        sheet.set_array_formula(range.start, range);
    }
    let mut workbook = Workbook::default();
    workbook.sheets.push(sheet);
    workbook.defined_names.push(DefinedName {
        name: "Table".into(),
        formula: "{1,2;3,4}".into(),
        local_sheet: None,
        hidden: false,
    });
    rebuild_and_recalc_all(&mut workbook, None);
    let values = values(&workbook, formulas);
    (workbook, values)
}

fn values(workbook: &Workbook, formulas: &[(&str, &str)]) -> Vec<CellValue> {
    let cells = formulas.iter().map(|(address, _)| {
        let at = CellRef::parse_a1(address).unwrap();
        workbook.sheets[0].cell(at).unwrap().value.clone()
    });
    cells.collect()
}

#[test]
fn an_edit_reaches_a_call_over_a_constant() {
    let formulas = [
        ("C1", "INDEX({1,2;3,4},A1*1,1)"),
        ("C2", "SERIESSUM(A1,0,1,{1,1,1})"),
        ("C3", "MMULT({1,2},A1:A1)"),
        ("C4", "MMULT({2;3},A1)"),
    ];
    let (mut workbook, before) = calculated(&formulas, None);
    assert_eq!(before, [n(1.0), n(3.0), e(ErrorValue::Value), n(2.0)]);
    let (mut graph, _) = rebuild_and_recalc_all(&mut workbook, None);
    let at = CellRef::new(0, 0);
    let mut edit = |value: CellValue| {
        let mut cell = workbook.sheets[0].cell(at).unwrap().clone();
        cell.value = value;
        workbook.sheets[0].set_cell(at, cell);
        recalc_after(&mut workbook, &mut graph, &[(SheetId(0), at)], None);
        values(&workbook, &formulas)
    };
    let after = edit(n(2.0));
    assert_eq!(after, [n(3.0), n(7.0), e(ErrorValue::Value), n(4.0)]);
    let date = CellValue::Text {
        value: "19/11/2021".into(),
    };
    assert_eq!(edit(date)[0], e(ErrorValue::Value));
}

#[test]
fn a_formula_checked_without_a_cell_reads_its_constant_whole() {
    let mut workbook = Workbook::default();
    workbook.sheets.push(Sheet::new("Data"));
    let formula = "MMULT({1,2;3,4},{1;1})";
    let context = EvalContext::new(&workbook, SheetId(0));
    let value = evaluate_entered_formula(&parse_formula(formula).unwrap(), &context, formula);
    assert_eq!(value, n(3.0));
}

#[test]
fn array_formulas_and_names_that_hold_a_constant_stay_as_they_are() {
    let (_, array) = calculated(&[("C1", "SERIESSUM(0.5,0,2,{1,1,1})")], Some("C1:C1"));
    assert_eq!(array, [n(1.0)]);
    let (_, named) = calculated(&[("C1", "INDEX(Table,2,2)")], None);
    assert_eq!(named, [e(ErrorValue::Value)]);
}

/// `INDEX` picks from a list in braces inside any other call too.
#[test]
fn index_picks_from_a_list_inside_another_call() {
    let t = |value: &str| CellValue::Text {
        value: value.into(),
    };
    for (formula, expected) in [
        ("100*INDEX({0.1,0.2,0.3},2)", n(20.0)),
        ("ROUND(INDEX({1.26,2.34},B1),1)", n(2.3)),
        ("IF(INDEX({1,2},2)=2,\"two\",\"other\")", t("two")),
        ("INDEX({\"Sun\",\"Mon\",\"Tue\"},A2)&\"day\"", t("Tueday")),
        ("TEXT(INDEX({1,2;3,4},B1,A1),\"0.0\")", t("3.0")),
        ("COUNTIF(A1:B2,INDEX({4;9},1))", n(1.0)),
        ("VLOOKUP(INDEX({9,3},1+1),A1:B2,2,FALSE)", n(4.0)),
        ("IFERROR(INDEX({1,2},5),\"none\")", t("none")),
        ("10*INDEX({1,2},1.9)", n(10.0)),
        ("10*INDEX({1,2},4294967297)", e(ErrorValue::Ref)),
        // as before: an index of 0, a text, a list without a second index, a
        // calculated one
        ("10*INDEX({1,2;3,4},0,2)", e(ErrorValue::Value)),
        ("10*INDEX({1,2},A3)", e(ErrorValue::Value)),
        ("10*INDEX({1,2;3,4},2)", e(ErrorValue::Value)),
        ("10*INDEX({1,2},MATCH(1,A1:B1,0))", e(ErrorValue::Value)),
        ("SUM(INDEX({1,2;3,4},0,2))", n(6.0)),
        ("SUM(A1:INDEX(A1:B2,2,2))", n(10.0)),
    ] {
        assert_eq!(entered(formula), expected, "{formula}");
    }
}

thread_local! {
    static WORK: std::cell::Cell<u32> = const { std::cell::Cell::new(0) };
}

/// an index with a call in it is refused before its cells are read: here 500,000, and
/// 700,000 more than one formula may read.
#[test]
fn index_over_a_list_reads_no_cells_for_an_index_it_refuses() {
    let mut sheet = Sheet::new("Data");
    for address in ["A500000", "B700000"] {
        let cell = Cell {
            value: n(1.0),
            ..Cell::default()
        };
        sheet.set_cell(CellRef::parse_a1(address).unwrap(), cell);
    }
    let mut workbook = Workbook::default();
    workbook.sheets.push(sheet);
    let context = EvalContext::new(&workbook, SheetId(0));
    let calculated = |formula: &str| {
        WORK.with(|work| work.set(0));
        xlsx_model::progress::set_hook(Some(|| WORK.with(|work| work.set(work.get() + 1))));
        let value = evaluate_entered_formula(&parse_formula(formula).unwrap(), &context, formula);
        xlsx_model::progress::set_hook(None);
        (value, WORK.with(std::cell::Cell::get))
    };
    let dear = "IFERROR(INDEX({1},SUM(A1:A500000)+SUM(B1:B700000)),0)";
    assert_eq!(calculated(dear), (n(0.0), 0));
    let (_, read) = calculated("SUM(A1:A500000)");
    assert!(read > 100, "{read}");
}
