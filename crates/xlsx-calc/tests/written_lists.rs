//! VLOOKUP, HLOOKUP and XMATCH over a table written as a list in braces, and the
//! formulas of a report whose results differed from excel's.

use xlsx_calc::{EvalContext, Expr, evaluate, parse_formula, rebuild_and_recalc_all};
use xlsx_model::{Cell, CellRef, CellValue, ErrorValue, Sheet, SheetId, Workbook};

fn n(value: f64) -> CellValue {
    CellValue::Number { value }
}

fn b(value: bool) -> CellValue {
    CellValue::Bool { value }
}

fn t(value: &str) -> CellValue {
    CellValue::Text {
        value: value.into(),
    }
}

fn e(value: ErrorValue) -> CellValue {
    CellValue::Error { value }
}

fn na() -> CellValue {
    e(ErrorValue::NA)
}

fn set(sheet: &mut Sheet, at: &str, value: CellValue, formula: Option<&str>) {
    let cell = Cell {
        value,
        formula: formula.map(str::to_owned),
        ..Cell::default()
    };
    sheet.set_cell(CellRef::parse_a1(at).unwrap(), cell);
}

/// each formula in an ordinary cell of column H, beside the cells of the report:
/// 1, TRUE, 0 and the text TRUE in A, the text 8 in B4, three days in C and an
/// empty text of a formula and a text in D.
fn check(cases: &[(&str, CellValue)]) {
    let mut sheet = Sheet::new("S");
    for (at, value) in [
        ("A1", n(1.0)),
        ("A2", b(true)),
        ("A3", n(0.0)),
        ("A4", t("TRUE")),
        ("B4", t("8")),
        ("C1", n(45_108.0)),
        ("C2", n(45_138.0)),
        ("C3", n(45_170.0)),
        ("D2", t("x")),
    ] {
        set(&mut sheet, at, value, None);
    }
    set(&mut sheet, "D1", CellValue::Empty, Some("\"\""));
    for (row, (formula, _)) in cases.iter().enumerate() {
        let at = format!("H{}", row + 1);
        set(&mut sheet, &at, CellValue::Empty, Some(formula));
    }
    let mut book = Workbook {
        sheets: vec![sheet],
        ..Workbook::default()
    };
    rebuild_and_recalc_all(&mut book, None);
    for (row, (formula, want)) in cases.iter().enumerate() {
        let cell = book.sheets[0].cell(CellRef::new(row as u32, 7)).unwrap();
        match (&cell.value, want) {
            (CellValue::Number { value }, CellValue::Number { value: want }) => {
                assert!((value - want).abs() < 1e-9, "{formula}: {value}");
            }
            (got, want) => assert_eq!(got, want, "{formula}"),
        }
    }
}

/// what excel stored.
#[test]
fn a_table_in_braces_is_searched_whole() {
    check(&[
        (r#"HLOOKUP(3, {1,2,3,4,5}, 1)"#, n(3.0)),
        (r#"HLOOKUP(3, {1,2,3,4,5}, 2)"#, e(ErrorValue::Ref)),
        (r#"HLOOKUP("a", {1,2,3,4,5}, 1)"#, na()),
        (r#"HLOOKUP(3, {1.1,2.2,3.3,4.4,5.5}, 1)"#, n(2.2)),
        (r#"HLOOKUP(3, {1,2,3}, 1,FALSE)"#, n(3.0)),
        (r#"HLOOKUP("a", {1,2,3,"a","b"}, 1,FALSE)"#, t("a")),
        (r#"HLOOKUP(3, {1,2,3;"a","b","c"}, 2,FALSE)"#, t("c")),
        (r#"HLOOKUP(6, {1,2,3;"a","b","c"}, 2,FALSE)"#, na()),
        (r#"HLOOKUP("s?", {"abc","sd","qwe"}, 1,FALSE)"#, t("sd")),
        (r#"HLOOKUP("*e", {"abc","sd","qwe"}, 1,FALSE)"#, t("qwe")),
        (
            r#"HLOOKUP("*e?2?", {"abc","sd","qwe123"}, 1,FALSE)"#,
            t("qwe123"),
        ),
        (
            r#"HLOOKUP("a*", {"c",TRUE,"AbC",65,63,61,"b","a",TRUE,FALSE}, 1, FALSE)"#,
            t("AbC"),
        ),
        (r#"HLOOKUP(614, {614;"Foobar"}, 2)"#, t("Foobar")),
        (r#"VLOOKUP(3, {1;2;3;4;5}, 1)"#, n(3.0)),
        (r#"VLOOKUP(3, {1;2;3;4;5}, 2)"#, e(ErrorValue::Ref)),
        (r#"VLOOKUP("a", {1;2;3;4;5}, 1)"#, na()),
        (r#"VLOOKUP(3, {1.1;2.2;3.3;4.4;5.5}, 1)"#, n(2.2)),
        (r#"VLOOKUP(3, {1;2;3}, 1,FALSE)"#, n(3.0)),
        (r#"VLOOKUP("a", {1;2;3;"a";"b"}, 1,FALSE)"#, t("a")),
        (r#"VLOOKUP(3, {1,"a";2,"b";3,"c"}, 2,FALSE)"#, t("c")),
        (r#"VLOOKUP(6, {1,"a";2,"b";3,"c"}, 2,FALSE)"#, na()),
        (r#"VLOOKUP("s?", {"abc";"sd";"qwe"}, 1,FALSE)"#, t("sd")),
        (r#"VLOOKUP("*e", {"abc";"sd";"qwe"}, 1,FALSE)"#, t("qwe")),
        (
            r#"VLOOKUP("*e?2?", {"abc";"sd";"qwe123"}, 1,FALSE)"#,
            t("qwe123"),
        ),
        (
            r#"VLOOKUP("a*", {"c";TRUE;"AbC";65;63;61;"b";"a";TRUE;FALSE}, 1, FALSE)"#,
            t("AbC"),
        ),
        (r#"VLOOKUP(614, {614,"Foobar"}, 2)"#, t("Foobar")),
        (r#"VLOOKUP(2,{1,"a";2,"b";3,"c"},2,FALSE)"#, t("b")),
        (r#"HLOOKUP(2,{1,2,3;"a","b","c"},2,FALSE)"#, t("b")),
        (r#"XMATCH("banana",{"apple","banana","cherry"})"#, n(2.0)),
        (r#"XMATCH("ban*",{"apple","banana","cherry"},2)"#, n(2.0)),
        (r#"XMATCH(30,{10,20,30,40,50})"#, n(3.0)),
        (r#"XMATCH(30,{10;20;30;40;50})"#, n(3.0)),
        (r#"XMATCH(35,{10,20,30,40,50},1)"#, n(4.0)),
        (r#"XMATCH(35,{10,20,30,40,50},-1)"#, n(3.0)),
        (r#"XMATCH(20,{10,20,20,30},0,-1)"#, n(3.0)),
        (r#"XMATCH(25,{10,20,30,40,50},1,2)"#, n(3.0)),
        (r#"XMATCH(25,{50,40,30,20,10},-1,-2)"#, n(4.0)),
        (r#"XMATCH(99,{10,20,30})"#, na()),
        (r#"HLOOKUP(20,{10,20,30;"a","b","c"},2)"#, t("b")),
        (
            r#"HLOOKUP("banana",{"apple","banana","cherry";1,2,3},2,FALSE)"#,
            n(2.0),
        ),
        (
            r#"HLOOKUP("ban*",{"apple","banana","cherry";1,2,3},2,FALSE)"#,
            n(2.0),
        ),
        (r#"HLOOKUP(99,{10,20,30;"a","b","c"},2,FALSE)"#, na()),
        (
            r#"HLOOKUP(20,{10,20,30;"a","b","c"},3)"#,
            e(ErrorValue::Ref),
        ),
        (r#"HLOOKUP(25,{10,20,30;"a","b","c"},2)"#, t("b")),
        (r#"VLOOKUP(20,{10,"a";20,"b";30,"c"},2)"#, t("b")),
        (
            r#"VLOOKUP("banana",{"apple",1;"banana",2;"cherry",3},2,FALSE)"#,
            n(2.0),
        ),
        (
            r#"VLOOKUP("ban*",{"apple",1;"banana",2;"cherry",3},2,FALSE)"#,
            n(2.0),
        ),
        (r#"VLOOKUP(99,{10,"a";20,"b";30,"c"},2,FALSE)"#, na()),
        (
            r#"VLOOKUP(20,{10,"a";20,"b";30,"c"},3)"#,
            e(ErrorValue::Ref),
        ),
        (r#"VLOOKUP(25,{10,"a";20,"b";30,"c"},2)"#, t("b")),
        (
            r#"HLOOKUP(3, {1,2,3;"a","b","c";"d","e","f"}, 2, 1)"#,
            t("c"),
        ),
        (r#"HLOOKUP("a",{1;3;"b";"d"},1,1)"#, na()),
        (r#"HLOOKUP("a",{1;3;"b";"d"},1,0)"#, na()),
        (r#"VLOOKUP("a",{1;3;"b";"d"},1,1)"#, na()),
        (r#"VLOOKUP("a",{1;3;"b";"d"},1,0)"#, na()),
        (
            r#"VLOOKUP(3, {1,"a","d";2,"b","e";3,"c","f"}, 2, 1)"#,
            t("c"),
        ),
        (r#"XMATCH(4,{5,4,3,2,1})"#, n(2.0)),
        (r#"XMATCH(4,{5,4,3,2,1},0,-1)"#, n(2.0)),
    ]);
}

#[test]
fn a_table_in_braces_takes_one_value_for_the_others() {
    check(&[
        ("VLOOKUP(A1,{1,\"a\";2,\"b\"},2,FALSE)", t("a")),
        ("VLOOKUP(A1+1,{1,\"a\";2,\"b\"},2,)", t("b")),
        ("VLOOKUP(MONTH(C2),{7,\"Jul\";8,\"Aug\"},2,FALSE)", t("Jul")),
        ("VLOOKUP(LEFT(D2),{\"x\",10},2,0)&\"!\"", t("10!")),
        ("IFERROR(VLOOKUP(9,{1,\"a\"},2,FALSE),\"none\")", t("none")),
        ("VLOOKUP(E1,{0,\"zero\"},2,FALSE)", t("zero")),
        ("VLOOKUP(1/0,{0,\"zero\"},2,FALSE)", e(ErrorValue::Div0)),
        ("VLOOKUP(1,{1,#N/A},2,FALSE)", na()),
        ("VLOOKUP(1,{1,\"a\"},0,FALSE)", e(ErrorValue::Value)),
        ("XMATCH(A1,{3,2,1})", n(3.0)),
    ]);
}

/// every other shape answers as it did.
#[test]
fn a_list_beside_ranges_or_other_lists_stays_as_it_was() {
    let value = || e(ErrorValue::Value);
    check(&[
        ("VLOOKUP({1,2},{1,\"a\";2,\"b\"},2,FALSE)", value()),
        ("VLOOKUP(A1:A3,{1,\"a\";2,\"b\"},2,FALSE)", value()),
        ("VLOOKUP(SUM(A1:A3),{1,\"a\";2,\"b\"},2,FALSE)", value()),
        ("VLOOKUP(1,{1,\"a\",\"b\"},{2,3},FALSE)", value()),
        ("VLOOKUP(1,{1,2;3,4}*1,2,FALSE)", value()),
        ("VLOOKUP(1,CHOOSE({1,2},A1:A2,C1:C2),2,FALSE)", value()),
        ("SUMPRODUCT(VLOOKUP(2,{1,10;2,20},2,FALSE))", value()),
        ("VLOOKUP(3,{3;2;1},1)", value()),
        ("HLOOKUP(3,{3,2,1},1,TRUE)", value()),
        ("XMATCH(3,{1,5,3},0,2)", value()),
        ("XMATCH(3,{1,5,3},0,-2)", value()),
        ("XMATCH(3,{1,2;3,4})", value()),
        ("XMATCH(5,{1,2;3,4},-1)", value()),
        ("XMATCH(\"b\",{\"a\",\"b\";\"c\",\"d\"})", value()),
        ("XMATCH(3,{1,2;3,4},0,-1)", value()),
        ("XMATCH(3,{1,2;3,4},0,2)", value()),
        ("ROWS({1;2})", value()),
    ]);
}

/// two long columns as a search mode are refused before they are added up.
#[test]
fn a_refused_list_leaves_the_rest_of_the_formula_its_cells() {
    let mut sheet = Sheet::new("S");
    let formula = "IFERROR(XMATCH(2,{1},0,SUM(B:C)),A1)";
    set(&mut sheet, "A1", n(8.0), None);
    set(&mut sheet, "B1", n(1.0), None);
    set(&mut sheet, "C600000", n(0.0), None);
    set(&mut sheet, "D1", n(7.0), Some(formula));
    let mut book = Workbook {
        sheets: vec![sheet],
        ..Workbook::default()
    };
    rebuild_and_recalc_all(&mut book, None);
    let cell = book.sheets[0].cell(CellRef::new(0, 3)).unwrap();
    assert_eq!(cell.value, n(8.0));
}

/// each value of a list is charged once, taken or refused, and a search mode
/// read for nothing is not.
#[test]
fn a_list_is_charged_once() {
    let mut sheet = Sheet::new("S");
    set(&mut sheet, "A1", n(2.0), None);
    let book = Workbook {
        sheets: vec![sheet],
        ..Workbook::default()
    };
    for (formula, want, visits) in [
        ("XMATCH(2,{1,2})", n(2.0), 2),
        ("VLOOKUP(2,{1,\"a\";2,\"b\"},2,FALSE)", t("b"), 4),
        ("XMATCH(1,{2,1},0,A1)", e(ErrorValue::Value), 2),
        ("XMATCH(3,{1,2;3,4},0,A1)", e(ErrorValue::Value), 4),
    ] {
        let ctx = EvalContext::new(&book, SheetId(0));
        let before = ctx.remaining_cells();
        let got = evaluate(&parse_formula(formula).unwrap(), &ctx);
        assert_eq!(got, want, "{formula}");
        assert_eq!(before - ctx.remaining_cells(), visits, "{formula}");
    }
}

#[test]
fn a_list_that_is_no_table_is_an_error() {
    let book = Workbook {
        sheets: vec![Sheet::new("S")],
        ..Workbook::default()
    };
    let ctx = EvalContext::new(&book, SheetId(0));
    for (cols, count) in [(0, 0), (0, 1), (2, 3)] {
        for (name, more) in [("XMATCH", 0), ("VLOOKUP", 1), ("HLOOKUP", 1)] {
            let values = vec![Expr::Number(1.0); count];
            let mut args = vec![Expr::Number(1.0), Expr::ArrayLiteral { cols, values }];
            args.resize(2 + more, Expr::Number(1.0));
            let got = evaluate(&Expr::func_call(name, args), &ctx);
            assert_eq!(got, e(ErrorValue::Value), "{name} {cols} {count}");
        }
    }
}

/// the results are excel's, for mac and with settings of the united states.
#[test]
fn the_reported_formulas_give_the_results_of_excel() {
    check(&[
        ("TRUNC(8.94-8,2)", n(0.94)),
        ("INT((0.1+0.7)*10)", n(8.0)),
        ("WORKDAY(DATE(2014,11,1),5)", n(41_950.0)),
        ("WORKDAY(DATE(2014,11,1),-5)", n(41_939.0)),
        ("WORKDAY(DATE(2014,11,1),5,\"2014-11-05\")", n(41_953.0)),
        (
            "NETWORKDAYS(DATE(2014,11,1),DATE(2014,11,30),\"2014-11-11\")",
            n(19.0),
        ),
        ("COUNTIF(A1:A4,1)", n(1.0)),
        ("COUNTIF(A1:A4,TRUE)", n(1.0)),
        ("COUNTIF(A1:A4,\">0\")", n(1.0)),
        ("COUNTIF(D1:D3,\"\")", n(2.0)),
        ("COUNTIF(C1:C3,\">=7/31/2023\")", n(2.0)),
        ("SUMIF(E1:E3,\">=\",C1:C3)", n(0.0)),
        ("VLOOKUP(2,{1,\"a\";2,\"b\"},2,FALSE)", t("b")),
        ("XMATCH(2,{1,2,3})", n(2.0)),
        ("(-8)^(1/3)", n(-2.0)),
        ("POWER(-8,1/3)", n(-2.0)),
        ("AVERAGE(1,)", n(0.5)),
        ("MIN(5,)", n(0.0)),
        ("COUNT(1,)", n(2.0)),
        ("HOUR(\"2020-01-02 7:45\")", n(7.0)),
        ("TIME(1,2.5,0)", n(62.0 / 1440.0)),
        ("DATEDIF(DATE(2008,1,1),DATE(2009,7,1),\"yd\")", n(182.0)),
        ("LCM(4,E1)", n(4.0)),
        ("GCD(12,B4)", n(4.0)),
        ("TEXT(-0.001,\"0.00\")", t("0.00")),
        ("HYPGEOM.DIST(5,4,12,20,TRUE)", n(1.0)),
    ]);
}
