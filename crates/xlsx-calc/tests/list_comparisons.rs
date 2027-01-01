//! AND, OR and XOR over one value compared with a list written in braces, and over the
//! texts of a list looked for in one cell: each value of the list counts. any other
//! shape answers as it did.

use xlsx_calc::{rebuild_and_recalc_all, recalc_after};
use xlsx_model::{Cell, CellRange, CellRef, CellValue, ErrorValue, Sheet, SheetId, Workbook};

fn n(value: f64) -> CellValue {
    CellValue::Number { value }
}

fn t(value: &str) -> CellValue {
    CellValue::Text {
        value: value.into(),
    }
}

fn b(value: bool) -> CellValue {
    CellValue::Bool { value }
}

fn e(value: ErrorValue) -> CellValue {
    CellValue::Error { value }
}

fn at(address: &str) -> CellRef {
    CellRef::parse_a1(address).unwrap()
}

/// A1:A3 hold 7, 2 and 13, B1 y, B2 nothing, B3 #N/A, C1 a Saturday, D1 a Greek word.
fn sheet() -> Sheet {
    let mut sheet = Sheet::new("Data");
    for (address, value) in [
        ("A1", n(7.0)),
        ("A2", n(2.0)),
        ("A3", n(13.0)),
        ("B1", t("y")),
        ("B3", e(ErrorValue::NA)),
        ("C1", n(44_002.0)),
        ("D1", t("ΟΔΟΣ")),
    ] {
        let cell = Cell {
            value,
            ..Cell::default()
        };
        sheet.set_cell(at(address), cell);
    }
    sheet
}

fn calculated(formula: &str, array: bool) -> CellValue {
    let mut sheet = sheet();
    let cell = Cell {
        formula: Some(formula.to_owned()),
        ..Cell::default()
    };
    sheet.set_cell(at("H50"), cell);
    if array {
        sheet.set_array_formula(at("H50"), CellRange::new(at("H50"), at("H50")));
    }
    let mut workbook = Workbook::default();
    workbook.sheets.push(sheet);
    rebuild_and_recalc_all(&mut workbook, None);
    workbook.sheets[0].cell(at("H50")).unwrap().value.clone()
}

/// the same answer in a plain formula, in an array formula, and in a call inside LET.
fn everywhere(rows: &[(&str, CellValue)]) {
    for (formula, expected) in rows {
        assert_eq!(calculated(formula, false), *expected, "{formula}");
        assert_eq!(calculated(formula, true), *expected, "{{{formula}}}");
        let inside = format!("_xlfn.LET(one,1,CHOOSE(one,{formula}))");
        assert_eq!(calculated(&inside, false), *expected, "{inside}");
    }
}

#[test]
fn and_or_and_xor_compare_every_value_of_a_list() {
    everywhere(&[
        ("OR(A2={7,2})", b(true)),
        ("OR(A2={7;13})", b(false)),
        ("OR({7,2}=A2)", b(true)),
        ("IF(OR(B1={\"x\",\"Y\"}),\"in\",\"out\")", t("in")),
        (
            "IF(OR(WEEKDAY(C1)={1,7}),\"weekend\",\"day\")",
            t("weekend"),
        ),
        ("OR(LEFT(B1&\"es\",1)={\"n\",\"y\"})", b(true)),
        ("AND(A2<>{7,2})", b(false)),
        ("AND(A2<>{7,13})", b(true)),
        ("AND({1,2,3}<=A2)", b(false)),
        ("XOR(A1>{5,6,9})", b(false)),
        ("OR(A1=1,A2={7,2})", b(true)),
        ("AND(OR(A1={1,7}),NOT(OR(A2={1,7})))", b(true)),
        ("OR(A2={1,2;3,4})", b(true)),
        // an empty cell is 0 and an empty text
        ("OR(B2={5,0})", b(true)),
        ("OR(B2={5,\"\"})", b(true)),
        ("OR(B3={1,2})", e(ErrorValue::NA)),
        ("OR(A1={7,#N/A})", e(ErrorValue::NA)),
        ("IFERROR(OR(B3={1,2}),\"none\")", t("none")),
    ]);
}

/// each text of a list, looked for in one cell.
#[test]
fn and_or_and_xor_look_for_every_text_of_a_list_in_a_cell() {
    everywhere(&[
        ("OR(ISNUMBER(SEARCH({\"q\",\"Y\"},B1)))", b(true)),
        ("OR(ISNUMBER(FIND({\"q\",\"Y\"},B1)))", b(false)),
        ("OR(ISNUMBER(FIND({\"q\",\"y\"},B1)))", b(true)),
        ("AND(ISNUMBER(SEARCH({\"y\",\"q\"},B1)))", b(false)),
        ("AND(ISNUMBER(SEARCH({\"y\",\"?\"},B1)))", b(true)),
        ("XOR(ISNUMBER(SEARCH({\"y\",\"*\",\"q\"},B1)))", b(false)),
        ("OR(ISNUMBER(SEARCH({\"q\",\"y\"},B2)))", b(false)),
        ("OR(ISNUMBER(SEARCH({\"q\",\"\"},B2)))", b(true)),
        ("OR(ISNUMBER(SEARCH({\"q\",\"y\"},B3)))", b(false)),
        ("OR(ISNUMBER(SEARCH({1,3},A3)))", b(true)),
        ("AND(ISNUMBER(SEARCH({\"ΟΔ\",\"ος\",\"Σ\"},D1)))", b(true)),
        (
            "IF(OR(ISNUMBER(SEARCH({\"q\",\"y\"},B1))),\"found\",\"none\")",
            t("found"),
        ),
    ]);
}

/// the other side can be a block, or the list means something else: such a formula
/// answers as it did.
#[test]
fn any_other_shape_with_a_list_keeps_its_answer() {
    for (formula, expected) in [
        ("COUNTA(IF(A1=7,7,{1,2}))", n(1.0)),
        ("OR(_xlfn.TEXTBEFORE(\"a-b\",{\"-\",\",\"})=\"a\")", b(true)),
        ("OR({2;1}=_xlfn.SEQUENCE(2))", b(false)),
        ("OR({1,2}={2,1})", b(false)),
        ("OR(A1:A3={2,7})", e(ErrorValue::Value)),
        ("OR(IFERROR(A1={1,7},SUM(E1:F600000)))", b(false)),
        ("OR(ISNUMBER(SEARCH({\"q\",\"y\"},B1:B3)))", b(false)),
        ("OR(ISNUMBER(MATCH({5,7},A1:A3,0)))", b(false)),
    ] {
        assert_eq!(calculated(formula, false), expected, "{formula}");
    }
}

/// the value beside a list is calculated once: 1,200 times this long text would pass
/// the limit of one formula.
#[test]
fn the_value_beside_a_list_is_calculated_once() {
    let list: Vec<String> = (1..=1_200).map(|value| value.to_string()).collect();
    let formula = format!("OR(LEN(REPT(\"Ω\",32000))={{{},32000}})", list.join(","));
    assert_eq!(calculated(&formula, false), b(true));
}

/// a formula that asks for the day answers without a clock what it did.
#[test]
fn a_comparison_with_the_day_follows_an_edit_without_a_clock() {
    let mut sheet = sheet();
    let formula = "OR(IFERROR(OR({#N/A,1}=WEEKDAY(TODAY())),FALSE),A1=3)";
    let cell = Cell {
        value: b(false),
        formula: Some(formula.to_owned()),
        ..Cell::default()
    };
    sheet.set_cell(at("H1"), cell);
    let mut workbook = Workbook::default();
    workbook.sheets.push(sheet);
    let (mut graph, _) = rebuild_and_recalc_all(&mut workbook, None);
    let mut edited = workbook.sheets[0].cell(at("A1")).unwrap().clone();
    edited.value = n(3.0);
    workbook.sheets[0].set_cell(at("A1"), edited);
    recalc_after(&mut workbook, &mut graph, &[(SheetId(0), at("A1"))], None);
    assert_eq!(workbook.sheets[0].cell(at("H1")).unwrap().value, b(true));
}

/// microsoft's example for NETWORKDAYS.INTL, and its kin.
#[test]
fn holidays_are_dates_written_as_texts() {
    let (from, to) = ("DATE(2014,11,1)", "DATE(2014,11,30)");
    let example = "NETWORKDAYS.INTL(DATE(2006,1,1),DATE(2006,2,1),7,{\"2006/1/2\",\"2006/1/16\"})";
    everywhere(&[(example, n(22.0))]);
    let days = "{\"2014-11-11\",\"2014-11-12\"}";
    everywhere(&[
        (&format!("NETWORKDAYS({from},{to},{days})"), n(18.0)),
        (&format!("NETWORKDAYS.INTL({from},{to},1,{days})"), n(18.0)),
        (&format!("WORKDAY({from},7,{days})"), n(41_956.0)),
        (&format!("WORKDAY.INTL({from},7,1,{days})"), n(41_956.0)),
        (&format!("NETWORKDAYS({from},{to},\"2014-11-11\")"), n(19.0)),
    ]);
    for days in ["{\"2014-11-11\",\"soon\"}", "B1", "\"soon\""] {
        everywhere(&[
            (
                &format!("NETWORKDAYS({from},{to},{days})"),
                e(ErrorValue::Value),
            ),
            (&format!("WORKDAY({from},7,{days})"), e(ErrorValue::Value)),
        ]);
    }
}
