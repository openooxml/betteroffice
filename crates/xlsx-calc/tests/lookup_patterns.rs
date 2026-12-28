use xlsx_calc::{EvalContext, evaluate, evaluate_array, parse_formula};
use xlsx_model::{Cell, CellRef, CellValue, ErrorValue, Sheet, SheetId, Workbook};

fn n(value: f64) -> CellValue {
    CellValue::Number { value }
}

fn t(value: &str) -> CellValue {
    CellValue::Text {
        value: value.into(),
    }
}

fn e(value: ErrorValue) -> CellValue {
    CellValue::Error { value }
}

/// the same keys down A1:A9 and across D1:L1, beside 1..9 in column B and in
/// row 2; A7 and J1 are blank.
fn workbook() -> Workbook {
    let keys = [
        Some(t("Apple pie")),
        Some(t("apple")),
        Some(t("a*c")),
        Some(t("abc")),
        Some(n(125.0)),
        Some(t("125")),
        None,
        Some(t("what?")),
        Some(t("x~y")),
    ];
    let mut sheet = Sheet::new("Keys");
    for (index, key) in keys.into_iter().enumerate() {
        let (row, col) = (index as u32, index as u32 + 3);
        let place = n(index as f64 + 1.0);
        for (at, value) in [
            (CellRef::new(row, 0), key.clone()),
            (CellRef::new(row, 1), Some(place.clone())),
            (CellRef::new(0, col), key),
            (CellRef::new(1, col), Some(place)),
        ] {
            let Some(value) = value else { continue };
            sheet.set_cell(
                at,
                Cell {
                    value,
                    ..Cell::default()
                },
            );
        }
    }
    let mut workbook = Workbook::default();
    workbook.sheets.push(sheet);
    workbook
}

fn check(formula: &str, expected: &CellValue) {
    check_in(&workbook(), formula, expected);
}

fn check_in(workbook: &Workbook, formula: &str, expected: &CellValue) {
    let expression = parse_formula(formula).unwrap();
    let context = EvalContext::new(workbook, SheetId(0));
    assert_eq!(
        evaluate(&expression, &context),
        *expected,
        "scalar: {formula}"
    );
    let context = EvalContext::new(workbook, SheetId(0));
    assert_eq!(
        evaluate_array(&expression, &context).into_scalar(),
        *expected,
        "array: {formula}"
    );
}

#[test]
fn exact_lookups_read_patterns_in_a_text_key() {
    for (key, place) in [
        (r#""app*""#, Some(1.0)),
        (r#""APP*E""#, Some(1.0)),
        (r#""appl?""#, Some(2.0)),
        (r#""*pie""#, Some(1.0)),
        (r#""a?c""#, Some(3.0)),
        (r#""a~*c""#, Some(3.0)),
        (r#""ab*""#, Some(4.0)),
        (r#""what~?""#, Some(8.0)),
        (r#""x~~y""#, Some(9.0)),
        (r#""abc""#, Some(4.0)),
        (r#""b*""#, None),
        (r#""a~?c""#, None),
        ("125", Some(5.0)),
        (r#""ap"&"ple*""#, Some(1.0)),
    ] {
        let expected = place.map_or(e(ErrorValue::NA), n);
        for formula in [
            format!("MATCH({key},A1:A9,0)"),
            format!("MATCH({key},D1:L1,0)"),
            format!("MATCH({key},IF(B1:B9>0,A1:A9),0)"),
            format!("VLOOKUP({key},A1:B9,2,FALSE)"),
            format!("HLOOKUP({key},D1:L2,2,FALSE)"),
            format!("XMATCH({key},A1:A9,2)"),
            format!("XLOOKUP({key},A1:A9,B1:B9,,2)"),
        ] {
            check(&formula, &expected);
        }
    }
}

#[test]
fn patterns_are_read_only_in_exact_and_wildcard_modes() {
    for (formula, expected) in [
        (r#"XMATCH("a*c",A1:A9)"#, n(3.0)),
        (r#"XMATCH("app*",A1:A9)"#, e(ErrorValue::NA)),
        (r#"XMATCH("app*",A1:A9,2,-1)"#, n(2.0)),
        (r#"MATCH("app*",A1:B9,0)"#, e(ErrorValue::NA)),
    ] {
        check(formula, &expected);
    }
}

/// the texts down A1 of an empty sheet.
fn column(texts: &[&str]) -> Workbook {
    let mut sheet = Sheet::new("Texts");
    for (row, text) in texts.iter().enumerate() {
        sheet.set_cell(
            CellRef::new(row as u32, 0),
            Cell {
                value: t(text),
                ..Cell::default()
            },
        );
    }
    let mut workbook = Workbook::default();
    workbook.sheets.push(sheet);
    workbook
}

#[test]
fn the_examples_of_excels_documentation_are_found() {
    let workbook = column(&[
        "Northeast",
        "Southeast",
        "smith",
        "smyth",
        "fy061",
        "fy06?",
        "Fontana",
    ]);
    for (formula, expected) in [
        (r#"MATCH("*east",A1:A7,0)"#, n(1.0)),
        (r#"XMATCH("*east",A1:A7,2,-1)"#, n(2.0)),
        (r#"MATCH("sm?th",A1:A7,0)"#, n(3.0)),
        (r#"XMATCH("sm?th",A1:A7,2,-1)"#, n(4.0)),
        (r#"MATCH("fy06?",A1:A7,0)"#, n(5.0)),
        (r#"MATCH("fy06~?",A1:A7,0)"#, n(6.0)),
        (r#"VLOOKUP("Fontan?",A1:A7,1,FALSE)"#, t("Fontana")),
    ] {
        check_in(&workbook, formula, &expected);
    }
}

#[test]
fn a_question_mark_stands_for_one_character_as_written() {
    let workbook = column(&["İzmir", "ΣΤΑΣΗ"]);
    for (formula, expected) in [
        (r#"MATCH("??mir",A1:A2,0)"#, n(1.0)),
        (r#"MATCH("???mir",A1:A2,0)"#, e(ErrorValue::NA)),
        (r#"MATCH("ΣΤΑΣ*",A1:A2,0)"#, n(2.0)),
        (r#"COUNTIF(A1:A2,"ΣΤΑΣ*")"#, n(1.0)),
        (r#"COUNTIF(A1:A2,"İ????")"#, n(1.0)),
        (r#"COUNTIF(A1:A2,"izmir*")"#, n(0.0)),
        (r#"MATCH("izmir*",A1:A2,0)"#, e(ErrorValue::NA)),
        (r#"XMATCH("izmir",A1:A2,2)"#, e(ErrorValue::NA)),
        (r#"XLOOKUP("izmir",A1:A2,A1:A2,"none",2)"#, t("none")),
        (r#"SEARCH("??b","aİb")"#, n(1.0)),
        (r#"SEARCH("i?b","İb")"#, e(ErrorValue::Value)),
    ] {
        check_in(&workbook, formula, &expected);
    }
}

/// A1 holds an error and A3 nothing before the match in A5.
#[test]
fn a_pattern_is_found_in_a_whole_column_or_row_past_errors_and_blank_cells() {
    let mut workbook = column(&["x", "abc", "", "a*c", "apple"]);
    let sheet = &mut workbook.sheets[0];
    let error = Cell {
        value: e(ErrorValue::Div0),
        ..Cell::default()
    };
    sheet.set_cell(CellRef::new(0, 0), error);
    sheet.set_cell(CellRef::new(2, 0), Cell::default());
    let apple = Cell {
        value: t("apple"),
        ..Cell::default()
    };
    sheet.set_cell(CellRef::new(6, 3), apple);
    for (formula, expected) in [
        (r#"MATCH("app*",A:A,0)"#, n(5.0)),
        (r#"MATCH("app*",7:7,0)"#, n(4.0)),
        (r#"VLOOKUP("app*",A:B,1,FALSE)"#, t("apple")),
        (r#"HLOOKUP("app*",7:8,1,FALSE)"#, t("apple")),
        (r#"XMATCH("a*",A:A,2,-1)"#, n(5.0)),
        (r#"MATCH("b*",A:A,0)"#, e(ErrorValue::NA)),
    ] {
        check_in(&workbook, formula, &expected);
    }
}

/// A2 holds an empty text, A3 nothing at all.
#[test]
fn a_star_alone_finds_an_empty_text_and_never_a_blank_cell() {
    let workbook = column(&["abc", ""]);
    for (formula, expected) in [
        (r#"MATCH("*",A2:A3,0)"#, n(1.0)),
        (r#"MATCH("?*",A2:A3,0)"#, e(ErrorValue::NA)),
        (r#"MATCH("*",A3:A3,0)"#, e(ErrorValue::NA)),
        (r#"VLOOKUP("*",A2:A3,1,FALSE)"#, t("")),
        (r#"VLOOKUP("*",A3:A3,1,FALSE)"#, e(ErrorValue::NA)),
        (r#"XMATCH("*",A1:A3,2,-1)"#, n(2.0)),
        (r#"XMATCH("?*",A1:A3,2,-1)"#, n(1.0)),
        (r#"XLOOKUP("*",A1:A3,A1:A3,"none",2,-1)"#, t("")),
        (r#"COUNTIF(A1:A3,"*")"#, n(2.0)),
        (r#"COUNTIF(A1:A3,"?*")"#, n(1.0)),
    ] {
        check_in(&workbook, formula, &expected);
    }
}

/// the blank cells between the data and the edge of the sheet never match.
#[test]
fn patterns_are_looked_up_in_ranges_to_the_last_row_and_column() {
    let workbook = workbook();
    for (formula, expected) in [
        (r#"MATCH("what~?",A2:A1048576,0)"#, 7.0),
        (r#"VLOOKUP("what~?",A2:B1048576,2,FALSE)"#, 8.0),
        (r#"HLOOKUP("what~?",D1:XFD2,2,FALSE)"#, 8.0),
        (r#"XMATCH("*",A2:A1048576,2,-1)"#, 8.0),
    ] {
        let context = EvalContext::new(&workbook, SheetId(0));
        let value = evaluate(&parse_formula(formula).unwrap(), &context);
        assert_eq!(value, n(expected), "{formula}");
    }
}

#[test]
fn xmatch_alone_in_a_cell_refuses_a_blank_pattern_a_sorted_search_and_a_block() {
    let workbook = workbook();
    for (formula, expected) in [
        (r#"XMATCH("",A1:A9,2)"#, e(ErrorValue::Value)),
        ("XMATCH(Z99,A1:A9,2)", e(ErrorValue::Value)),
        (r#"XMATCH("app*",A1:A9,2,2)"#, e(ErrorValue::Value)),
        (r#"XMATCH("app*",A1:B9,2)"#, e(ErrorValue::Value)),
        (r#"XMATCH("abc",A1:A9,0,-1E+19)"#, e(ErrorValue::Value)),
    ] {
        let context = EvalContext::new(&workbook, SheetId(0));
        let value = evaluate(&parse_formula(formula).unwrap(), &context);
        assert_eq!(value, expected, "{formula}");
    }
}

#[test]
fn vlookup_refuses_a_key_over_255_characters() {
    for (length, expected) in [(255, ErrorValue::NA), (256, ErrorValue::Value)] {
        let formula = format!(r#"VLOOKUP(REPT("a",{length}),A1:B9,2,FALSE)"#);
        check(&formula, &e(expected));
    }
}

#[test]
fn search_reads_patterns_and_find_does_not() {
    for (formula, expected) in [
        (r#"SEARCH("x*2*b","AAAXYZ123ABCZZZ")"#, n(4.0)),
        (r#"SEARCH("x*2*b","NXYZ12563JKLB")"#, n(2.0)),
        (r#"SEARCH("*z","XYZ")"#, n(1.0)),
        (r#"SEARCH("x?z","aXBz")"#, n(2.0)),
        (r#"SEARCH("x?z","xyy")"#, e(ErrorValue::Value)),
        (r#"SEARCH("~*","apple*")"#, n(6.0)),
        (r#"SEARCH("~?","apple?")"#, n(6.0)),
        (r#"SEARCH("~~","apple~")"#, n(6.0)),
        (r#"SEARCH("a?","abcabd",2)"#, n(4.0)),
        (r#"SEARCH("?b","İb")"#, n(1.0)),
        (r#"FIND("*","a*b")"#, n(2.0)),
        (r#"FIND("a?c","abc")"#, e(ErrorValue::Value)),
    ] {
        check(formula, &expected);
    }
}
