use betteroffice_xlsx::{
    CalculationOptions, CellRange, CellRef, CellValue, DefinedName, FormatConventions,
    ProtectedSheets, Sheet, SheetId, Workbook, WorkbookModel, delocalize_formula, localize_formula,
};
use xlsx_calc::FormulaLocale;

const SHEET: SheetId = SheetId(0);

fn workbook(names: &[(&str, &str)]) -> Workbook {
    let mut model = WorkbookModel::default();
    model.sheets.push(Sheet::new("Blad1"));
    model.sheets.push(Sheet::new("SOM"));
    model
        .defined_names
        .extend(names.iter().map(|(name, formula)| DefinedName {
            name: (*name).into(),
            formula: (*formula).into(),
            local_sheet: None,
            hidden: false,
        }));
    Workbook::from_model(model).unwrap()
}

fn dutch() -> FormatConventions {
    FormatConventions {
        formula_locale: Some("nl-NL".into()),
        ..Default::default()
    }
}

fn at(address: &str) -> CellRef {
    CellRef::parse_a1(address).unwrap()
}

fn enter(workbook: &mut Workbook, address: &str, input: &str) {
    workbook
        .edit_cell_with_separators(
            SHEET,
            at(address),
            input,
            CalculationOptions::default(),
            ProtectedSheets::Refuse,
            &dutch(),
        )
        .unwrap();
}

fn shown(workbook: &Workbook, address: &str) -> String {
    let json = workbook
        .range_cells_json_with_separators(
            SHEET,
            CellRange::parse_a1(address).unwrap(),
            Some(&dutch()),
        )
        .unwrap();
    let cells: serde_json::Value = serde_json::from_str(&json).unwrap();
    cells[0][0]["input"].as_str().unwrap().to_owned()
}

fn english(workbook: &Workbook, address: &str) -> String {
    workbook.cell(SHEET, at(address)).unwrap().input
}

#[track_caller]
fn both_ways(english: &str, dutch: &str) {
    assert_eq!(localize_formula(english, "nl"), dutch);
    assert_eq!(delocalize_formula(dutch, "nl"), english);
}

#[test]
fn every_function_round_trips() {
    let locale = FormulaLocale::find("nl").unwrap();
    assert!(locale.functions().len() > 500);
    for (english, dutch) in locale.functions() {
        both_ways(
            &format!("={english}(A1,1.5,\"{english}(,;)\")"),
            &format!("={dutch}(A1;1,5;\"{english}(,;)\")"),
        );
        let typed = dutch.to_lowercase();
        let expected = if english == dutch { &typed } else { *english };
        assert_eq!(
            delocalize_formula(&format!("={typed}(a1;2)"), "nl"),
            format!("={expected}(a1,2)")
        );
        if english == dutch || locale.english(english).is_none() {
            assert_eq!(
                delocalize_formula(&format!("={english}(A1;2)"), "nl"),
                format!("={english}(A1,2)")
            );
        }
        assert_eq!(
            delocalize_formula(&format!("={english}(A1,B1)"), "nl"),
            format!("={english}(A1,B1)")
        );
    }
}

#[test]
fn every_part_of_a_formula_is_translated() {
    for (english, dutch) in [
        ("=SUM(A1,B1)", "=SOM(A1;B1)"),
        ("=IF(A1>0,\"ja\",\"nee\")", "=ALS(A1>0;\"ja\";\"nee\")"),
        ("=1.5+0.25*1.5E-3", "=1,5+0,25*1,5E-3"),
        ("=IF(TRUE,FALSE,TRUE())", "=ALS(WAAR;ONWAAR;WAAR())"),
        ("=SUM({1.5,2;3,4})", "=SOM({1,5\\2;3\\4})"),
        ("={TRUE,\"a\";#N/A,-1}", "={WAAR\\\"a\";#N/B\\-1}"),
        ("=SUM((A1:A2,B1:B2))", "=SOM((A1:A2;B1:B2))"),
        ("=SUM(1:3,A:A)", "=SOM(1:3;A:A)"),
        ("=A1:INDEX(A:A,3)", "=A1:INDEX(A:A;3)"),
        ("=SUM( A1 , 2 )", "=SOM( A1 ; 2 )"),
        ("=IF(A1,,1)", "=ALS(A1;;1)"),
        ("=BYROW(A1:B2,SUM)", "=BYROW(A1:B2;SOM)"),
        ("=LET(x,1.5,x+MAX(x,2))", "=LET(x;1,5;x+MAX(x;2))"),
        (
            "=Blad1!#REF!+[1]Blad1!#REF!",
            "=Blad1!#VERW!+[1]Blad1!#VERW!",
        ),
    ] {
        both_ways(english, dutch);
    }
    for (english, dutch) in FormulaLocale::find("nl").unwrap().errors() {
        both_ways(
            &format!("=ISERROR({english})"),
            &format!("=ISFOUT({dutch})"),
        );
        assert_eq!(
            delocalize_formula(&format!("=ISFOUT({english})"), "nl"),
            format!("=ISERROR({english})")
        );
    }
}

#[test]
fn names_text_and_references_are_left_alone() {
    for (english, dutch) in [
        ("=\"SUM(1,5) TRUE\"&A1", "=\"SUM(1,5) TRUE\"&A1"),
        ("=SUM('IF(1,2)'!A1,1)", "=SOM('IF(1,2)'!A1;1)"),
        ("=SUM(IF!A1,1)", "=SOM(IF!A1;1)"),
        ("=SUM(SOM!A1:B2,1)", "=SOM(SOM!A1:B2;1)"),
        ("=SUM(IF[SUM],1)", "=SOM(IF[SUM];1)"),
        (
            "=SUM(T[[#Headers],[SUM 1,5]],1)",
            "=SOM(T[[#Headers],[SUM 1,5]];1)",
        ),
        ("=SUM+IF", "=SUM+IF"),
        ("=[1]!SUM(A1,1)", "=[1]!SUM(A1;1)"),
        ("=MYFUNC(A1,1.5)", "=MYFUNC(A1;1,5)"),
        ("=LET(SOM,1,SOM+1)", "=LET(SOM;1;SOM+1)"),
        (
            "=LET(als,LAMBDA(x,x+1),als(3))",
            "=LET(als;LAMBDA(x;x+1);als(3))",
        ),
    ] {
        both_ways(english, dutch);
    }
}

#[test]
fn english_is_read_where_it_is_unambiguous() {
    for (typed, english) in [
        ("=SUM(A1;B1)", "=SUM(A1,B1)"),
        ("=SUM(A1,B1)", "=SUM(A1,B1)"),
        ("=SOM(A1,B1)", "=SUM(A1,B1)"),
        ("=IF(A1>0,1,5)", "=IF(A1>0,1,5)"),
        ("=A1*1.5", "=A1*1.5"),
        ("=TRUE", "=TRUE"),
        ("=NORM.INV(0.5,0,1)", "=NORM.INV(0.5,0,1)"),
        ("=NORM.INV(0,5;0;1)", "=NORMINV(0.5,0,1)"),
        ("=SUM(1,5)", "=SUM(1.5)"),
        ("=SUM(A1,1)", "=SUM(A1,1)"),
        ("=LET(x,1,2)", "=LET(x,1,2)"),
        ("=LET(waar,2,3)", "=LET(waar,2,3)"),
        ("=SUM({1,2;3,4})", "=SUM({1.2;3.4})"),
    ] {
        assert_eq!(delocalize_formula(typed, "nl"), english, "{typed}");
    }
}

#[test]
fn text_that_is_no_formula_is_unchanged() {
    for typed in [
        "",
        "=",
        "=SOM(",
        "=SOM(A1;",
        "=SOM(A1;B1",
        "=ALS(A1>0;\"ja",
        "=SOM(A1;;B1))",
        "=1,5,2",
        "=1;5",
        "='Blad",
        "=SOM(T[",
        "={1\\2",
        "=#N/",
        "=SOM(1.5;2)",
        "=\u{1f600}(1;2)",
        "=A1#;",
        ";",
        "\\",
    ] {
        assert_eq!(delocalize_formula(typed, "nl"), typed);
    }
    for typed in ["", "=", "=SUM(", "=SUM(A1,", "=1.5.2", "=\"a"] {
        assert_eq!(localize_formula(typed, "nl"), typed);
    }
    let long = format!("=SOM({}1)", "1;".repeat(20_000));
    assert_eq!(delocalize_formula(&long, "nl"), long);
}

#[test]
fn other_languages_stay_english() {
    for locale in ["en-US", "xx", ""] {
        assert_eq!(localize_formula("=SUM(A1,1.5)", locale), "=SUM(A1,1.5)");
        assert_eq!(delocalize_formula("=SOM(A1;1,5)", locale), "=SOM(A1;1,5)");
    }
    assert_eq!(localize_formula("SUM(A1,1.5)", "nl-BE"), "SOM(A1;1,5)");
    assert_eq!(
        localize_formula("=_xlfn.XLOOKUP(1,A:A,B:B)", "nl"),
        "=X.ZOEKEN(1;A:A;B:B)"
    );
}

#[test]
fn a_typed_formula_is_stored_calculated_and_saved_in_english() {
    let mut workbook = workbook(&[]);
    enter(&mut workbook, "A1", "2");
    enter(&mut workbook, "B1", "=SOM(A1;1,5)");
    assert_eq!(english(&workbook, "B1"), "=SUM(A1,1.5)");
    assert_eq!(shown(&workbook, "B1"), "=SOM(A1;1,5)");
    let cell = workbook.sheet(SHEET).unwrap().cell(at("B1")).unwrap();
    assert_eq!(cell.value, CellValue::Number { value: 3.5 });

    enter(
        &mut workbook,
        "B1",
        "=ALS(A1>1;X.ZOEKEN(2;A1:A2;A1:A2);#N/B)",
    );
    assert_eq!(
        english(&workbook, "B1"),
        "=IF(A1>1,XLOOKUP(2,A1:A2,A1:A2),#N/A)"
    );
    workbook.undo(CalculationOptions::default()).unwrap();
    assert_eq!(shown(&workbook, "B1"), "=SOM(A1;1,5)");
    workbook.redo(CalculationOptions::default()).unwrap();

    let saved = workbook.save().unwrap();
    let parts = ooxml_opc::unzip_parts(&saved).unwrap();
    let (_, sheet) = parts
        .iter()
        .find(|(name, _)| name == "xl/worksheets/sheet1.xml")
        .unwrap();
    let sheet = String::from_utf8(sheet.clone()).unwrap();
    assert!(
        sheet.contains("_xlfn.XLOOKUP(2,A1:A2,A1:A2),#N/A)"),
        "{sheet}"
    );

    let mut reopened = Workbook::open(&saved).unwrap();
    let input = shown(&reopened, "B1");
    assert_eq!(input, "=ALS(A1>1;X.ZOEKEN(2;A1:A2;A1:A2);#N/B)");
    let version = reopened.version();
    enter(&mut reopened, "B1", &input);
    assert_eq!(reopened.version(), version);
    assert_eq!(reopened.save().unwrap(), saved);

    enter(&mut workbook, "B1", "");
    assert_eq!(shown(&workbook, "B1"), "");
}

#[test]
fn an_unfinished_formula_keeps_the_typed_text() {
    let mut workbook = workbook(&[]);
    enter(&mut workbook, "A1", "=SOM(1,5;");
    let cell = workbook.sheet(SHEET).unwrap().cell(at("A1")).unwrap();
    assert_eq!(
        cell.value,
        CellValue::Text {
            value: "=SOM(1,5;".into()
        }
    );
    assert_eq!(cell.formula, None);
}

#[test]
fn defined_names_win_over_translated_names() {
    let mut workbook = workbook(&[("ALS", "LAMBDA(x,x+1)"), ("WAAR", "Blad1!$A$1")]);
    for (typed, stored) in [
        ("=ALS(1)", "=ALS(1)"),
        ("=WAAR+1,5", "=WAAR+1.5"),
        ("=SOM(WAAR;1)", "=SUM(WAAR,1)"),
        ("=IF(1;2;3)", "=IF(1,2,3)"),
    ] {
        enter(&mut workbook, "B2", typed);
        assert_eq!(english(&workbook, "B2"), stored, "{typed}");
    }
    enter(&mut workbook, "B2", "=SOM(WAAR;1)");
    assert_eq!(shown(&workbook, "B2"), "=SOM(WAAR;1)");
}

#[test]
fn a_formula_kept_as_shown_keeps_its_stored_text() {
    let mut workbook = workbook(&[]);
    workbook
        .edit_cell(
            SHEET,
            at("A1"),
            "=sum(b1,true)",
            CalculationOptions::default(),
        )
        .unwrap();
    let version = workbook.version();
    let input = shown(&workbook, "A1");
    assert_eq!(input, "=SOM(b1;WAAR)");
    enter(&mut workbook, "A1", &input);
    assert_eq!(english(&workbook, "A1"), "=sum(b1,true)");
    assert_eq!(workbook.version(), version);
}

#[test]
fn booleans_and_functions_are_read_in_one_language() {
    for (typed, english) in [
        ("=ALS(WAAR,\"ja\",\"nee\")", "=IF(TRUE,\"ja\",\"nee\")"),
        ("=ALS(ONWAAR;1;2)", "=IF(FALSE,1,2)"),
        ("=SOM(WAAR!A1;T[WAAR])", "=SUM(WAAR!A1,T[WAAR])"),
    ] {
        assert_eq!(delocalize_formula(typed, "nl"), english, "{typed}");
    }
    both_ways("=LET(waar,2,waar+1)", "=LET(waar;2;waar+1)");
    let mut workbook = workbook(&[("WAAR", "Blad1!$A$1")]);
    enter(&mut workbook, "B2", "=ALS(WAAR,1,2)");
    assert_eq!(english(&workbook, "B2"), "=IF(WAAR,1,2)");
}

#[test]
fn a_cell_after_a_comma_is_no_exponent() {
    for (typed, english) in [
        ("=SUM(1,E2)", "=SUM(1,E2)"),
        ("=ALS(A1>1,E2,F2)", "=IF(A1>1,E2,F2)"),
        ("=SUM(1,E-A1)", "=SUM(1,E-A1)"),
        ("=SOM(1,E-3)", "=SUM(1.E-3)"),
        ("=SOM(1,E+3;2)", "=SUM(1.E+3,2)"),
        ("=1,5E2", "=1.5E2"),
        ("=SOM(1E2;2)", "=SUM(1E2,2)"),
    ] {
        assert_eq!(delocalize_formula(typed, "nl"), english, "{typed}");
    }
}
