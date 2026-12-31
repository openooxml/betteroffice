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
    assert_eq!(
        delocalize_formula("=ALS(B1=0;#DEEL/0!;1)", "nl"),
        "=IF(B1=0,#DIV/0!,1)"
    );
    for (english, dutch) in FormulaLocale::find("nl").unwrap().errors() {
        if *dutch == "#DEEL/0!" {
            continue;
        }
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
        ("=MAX(1,5)", "=MAX(1.5)"),
        ("=SOM(1,5)&\"_xlfn.\"", "=SUM(1.5)&\"_xlfn.\""),
        ("=SOM(1,5)*'_xlfn.a'!B1", "=SUM(1.5)*'_xlfn.a'!B1"),
        ("=SUM(A1,1)", "=SUM(A1,1)"),
        ("=LET(x,1,2)", "=LET(x,1,2)"),
        ("=LET(waar,2,3)", "=LET(waar,2,3)"),
        ("={1,2;3,4}", "={1.2;3.4}"),
    ] {
        assert_eq!(delocalize_formula(typed, "nl"), english, "{typed}");
    }
}

#[test]
fn the_function_names_say_which_language_a_formula_is_in() {
    for typed in [
        "=SUM(1,5)",
        "=SUM({1,2;3,4})",
        "=IF(A1>0,1)",
        "=ROUND(A1*2,0)",
        "=AVERAGE(,2)",
        "=SEQUENCE(,5)",
        "=SUM(10,2%)",
        "=SUM(1,2+3,4)",
        "=LOG(SUM(A1)+1,10)",
        "=MAX(A1=TRUE,10,2)",
        "=IF(MAX(1,5)>2,3)",
        "=_xlfn.CONCAT(A1*2,0)",
        "=_xlfn.STDEV.S(1,5)",
        "=_xlfn._xll.FOO(1,5)",
    ] {
        assert_eq!(delocalize_formula(typed, "nl"), typed);
    }
    for (typed, english) in [
        ("=SOM(1,5)", "=SUM(1.5)"),
        ("=SOM(1,5;2)", "=SUM(1.5,2)"),
        ("=SUM(1,5;2)", "=SUM(1.5,2)"),
        ("=IF(A1>0,5;SUM(1,5);2)", "=IF(A1>0.5,SUM(1.5),2)"),
        ("=ALS(A1>0;SUM(1,5);2)", "=IF(A1>0,SUM(1.5),2)"),
        ("=IF(SOM(A1,B1)>0,1)", "=IF(SUM(A1,B1)>0,1)"),
        ("=1,5*A1", "=1.5*A1"),
        ("=1,5*A1+(B1=TRUE)", "=1.5*A1+(B1=TRUE)"),
        ("=MAX(10,2)", "=MAX(10.2)"),
        ("=MAX(10,-2)", "=MAX(10,-2)"),
        ("=LOG(A1+1,10)", "=LOG(A1+1.10)"),
        ("=LOG(A1,10)", "=LOG(A1,10)"),
        ("=INDEX(A1:A9,3)-MAX(B1,0)", "=INDEX(A1:A9,3)-MAX(B1,0)"),
        ("=MAX(B2,0)/MAX(B2:B9,1)", "=MAX(B2,0)/MAX(B2:B9,1)"),
        ("=SOM(A1:A3,5)-MAX(A1,2)", "=SUM(A1:A3,5)-MAX(A1,2)"),
        ("=MAX(1:1,5)", "=MAX(1:1,5)"),
        ("=MAX({1\\,5})", "=MAX({1,.5})"),
        ("=GEMIDDELDE(1,)", "=AVERAGE(1.)"),
        ("=GEMIDDELDE(10,-2)", "=AVERAGE(10.-2)"),
        ("=SOM(1,;2)", "=SUM(1.,2)"),
        ("=MAX(1,;2)", "=MAX(1.,2)"),
        ("=1,+2", "=1.+2"),
        ("=1,", "=1."),
    ] {
        assert_eq!(delocalize_formula(typed, "nl"), english, "{typed}");
    }
    let mut workbook = workbook(&[("SOM", "LAMBDA(x,y,x+y)")]);
    enter(&mut workbook, "B2", "=SOM(1,5)");
    assert_eq!(english(&workbook, "B2"), "=SOM(1.5)");
}

#[test]
fn a_comma_without_a_digit_behind_it_is_no_decimal() {
    for (typed, english) in [
        ("=AVERAGE(10,-2)", "=AVERAGE(10,-2)"),
        ("=SUM(1,-2,3)", "=SUM(1,-2,3)"),
        ("=SUM(1,+2)", "=SUM(1,+2)"),
        ("=ROUND(123,-1)", "=ROUND(123,-1)"),
        ("=AVERAGE(1,)", "=AVERAGE(1,)"),
        ("=SUM(1, 2)", "=SUM(1, 2)"),
        ("=IF(1,\"a\",2)", "=IF(1,\"a\",2)"),
        ("=SUM(1,E2)", "=SUM(1,E2)"),
        ("=SUM(1,(2))", "=SUM(1,(2))"),
        ("={1,-2;3,-4}", "={1,-2;3,-4}"),
        ("=SOM(1,5;-2)", "=SUM(1.5,-2)"),
        ("=SOM(1;,5)", "=SUM(1,.5)"),
        ("=SOM({1,5\\-2;3\\-4})", "=SUM({1.5,-2;3,-4})"),
    ] {
        assert_eq!(delocalize_formula(typed, "nl"), english, "{typed}");
    }
}

/// What stands before and behind the comma between two arguments.
const BEFORE: [&str; 17] = [
    "", "10", "1.5", "A1*2", "A1>0", "B1+1", "5%", "-3", "A1", "$A$1", "A1:B2", "\"a\"", "(2)",
    "{1,2}", "TRUE", "#N/A", "SUM(1)",
];
const BEHIND: [&str; 27] = [
    "",
    "0",
    "2",
    "2%",
    "2+3,4",
    "-2",
    "+2",
    " 2",
    ".5",
    "2.5",
    "-.5",
    "\"a\"",
    "\"1,5\"",
    "A2",
    "-A2",
    "$A$2",
    "E2",
    "A1:B2",
    "Blad1!A1",
    "'SOM'!A1",
    "{3,4}",
    "{-1;2}",
    "(2)",
    "TRUE",
    "#N/A",
    "SUM(1)",
    "SUM(1,-2)",
];

#[test]
fn every_function_keeps_its_english_arguments() {
    for (english, dutch) in FormulaLocale::find("nl").unwrap().functions() {
        let both = [
            "10,-2", "10,+2", "1,", "10,\"a\"", "10,A1", "A1,2", "10,{1,2}", "10,,-2",
        ];
        let only_english = [
            "10,2", "A1*2,0", "A1>0,1", ",5", "10,2%", "1,2,3", "A1,1,2", "A1*2,0,1", "1,2,A1",
            "1,A1,2", "A1>0,1,5", ",1,2", "1,2+3,4", "{1,2},3",
        ];
        let both_languages = english == dutch || ["NORM.INV", "GAMMA.INV"].contains(english);
        for arguments in both
            .iter()
            .chain(only_english.iter().filter(|_| !both_languages))
        {
            let typed = format!("={english}({arguments})");
            assert_eq!(delocalize_formula(&typed, "nl"), typed);
            assert_eq!(
                delocalize_formula(&localize_formula(&typed, "nl"), "nl"),
                typed
            );
        }
    }
}

#[test]
fn english_typed_with_dutch_on_is_the_same_formula() {
    let values = |workbook: &mut Workbook| {
        for (address, value) in [
            ("A1", "3"),
            ("B1", "5"),
            ("A2", "-7"),
            ("B2", "x"),
            ("E2", "4"),
        ] {
            workbook
                .edit_cell(SHEET, at(address), value, CalculationOptions::default())
                .unwrap();
        }
    };
    let (mut dutch, mut plain) = (workbook(&[]), workbook(&[]));
    values(&mut dutch);
    values(&mut plain);
    let typed_in = |workbook: &mut Workbook, text: &str, conventions: &FormatConventions| {
        let edit = workbook.edit_cell_with_separators(
            SHEET,
            at("D1"),
            text,
            CalculationOptions::default(),
            ProtectedSheets::Refuse,
            conventions,
        );
        let cell = workbook.sheet(SHEET).unwrap().cell(at("D1"));
        let cell = cell.map(|cell| (cell.formula.clone(), cell.value.clone()));
        (edit.is_ok(), cell)
    };
    for function in ["SUM", "AVERAGE", "ROUND", "IF", "COUNTIF"] {
        for before in BEFORE {
            for behind in BEHIND {
                let typed = format!("={function}({before},{behind})");
                let english = FormatConventions::default();
                typed_in(&mut plain, "", &english);
                let expected = typed_in(&mut plain, &typed, &english);
                for entry in [typed.clone(), localize_formula(&typed, "nl")] {
                    typed_in(&mut dutch, "", &self::dutch());
                    let stored = typed_in(&mut dutch, &entry, &self::dutch());
                    assert_eq!(stored, expected, "{entry} for {typed}");
                }
            }
        }
    }
}

#[test]
fn a_space_before_the_bracket_is_part_of_the_call() {
    for (english, dutch) in [
        ("=SUM (A1,B1)", "=SOM (A1;B1)"),
        ("=IF (TRUE,1,2)", "=ALS (WAAR;1;2)"),
        ("=LET (x,1,x+SUM (2,3))", "=LET (x;1;x+SOM (2;3))"),
    ] {
        both_ways(english, dutch);
    }
}

#[test]
fn a_cell_or_a_bound_name_before_a_spaced_bracket_is_no_call() {
    for text in [
        "=SUM(A1:NHW2 (1:2))",
        "=NHW2 (A1:B2)",
        "=XNPV (A1,B1:B3,C1:C3)",
    ] {
        assert_eq!(delocalize_formula(text, "nl"), text);
        assert_eq!(
            delocalize_formula(&localize_formula(text, "nl"), "nl"),
            text
        );
    }
    assert_eq!(
        delocalize_formula("=LET(norm.inv;1;norm.inv (2))", "nl"),
        "=LET(norm.inv,1,norm.inv (2))"
    );
    both_ways("=LET(sum,A1:B2,sum (A1:A2))", "=LET(sum;A1:B2;sum (A1:A2))");
    both_ways("=XNPV(A1,B1:B3,C1:C3)", "=NHW2(A1;B1:B3;C1:C3)");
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
        ("=SOM(1,E2)", "=SUM(1,E2)"),
        ("=SOM(1,e2)", "=SUM(1,e2)"),
        ("=SOM(1,D2)", "=SUM(1,D2)"),
        ("=ALS(A1=1,E2;0)", "=ALS(A1=1,E2;0)"),
        ("=GEMIDDELDE(1,E2)", "=AVERAGE(1,E2)"),
        ("=SOM(1,;2)", "=SUM(1.,2)"),
        ("=SUM(1,E-A1)", "=SUM(1,E-A1)"),
        ("=SOM(1,E-3)", "=SUM(1,E-3)"),
        ("=SOM(1,E+3;2)", "=SOM(1,E+3;2)"),
        ("=SOM(1,5E+3;2)", "=SUM(1.5E+3,2)"),
        ("=1,5E2", "=1.5E2"),
        ("=SOM(1E2;2)", "=SUM(1E2,2)"),
    ] {
        assert_eq!(delocalize_formula(typed, "nl"), english, "{typed}");
    }
    let mut book = workbook(&[]);
    enter(&mut book, "E2", "5");
    enter(&mut book, "A1", "=SOM(1,E2)");
    assert_eq!(english(&book, "A1"), "=SUM(1,E2)");
    for text in ["==SUM(A1,1)", "==SOM(A1;1)"] {
        assert_eq!(localize_formula(text, "nl"), text);
        assert_eq!(delocalize_formula(text, "nl"), text);
    }
}

#[test]
fn functions_typed_in_dutch_calculate_by_excels_rules() {
    let mut workbook = workbook(&[]);
    for (address, input) in [
        ("A1", "1"),
        ("A2", "=WAAR"),
        ("A3", "0"),
        ("A4", "=\"TRUE\""),
        ("B2", "=\"8\""),
    ] {
        enter(&mut workbook, address, input);
    }
    for (dutch, stored, expected) in [
        ("=AANTAL.ALS(A1:A4;1)", "=COUNTIF(A1:A4,1)", 1.0),
        ("=AANTAL.ALS(A1:A4;WAAR)", "=COUNTIF(A1:A4,TRUE)", 1.0),
        (
            "=AANTALLEN.ALS(A1:A4;\">=0\";A1:A4;\"<>1\")",
            "=COUNTIFS(A1:A4,\">=0\",A1:A4,\"<>1\")",
            1.0,
        ),
        ("=SOM.ALS(A1:A4;\">0\")", "=SUMIF(A1:A4,\">0\")", 1.0),
        ("=SOMMEN.ALS(A1:A4;A1:A4;1)", "=SUMIFS(A1:A4,A1:A4,1)", 1.0),
        (
            "=GEMIDDELDE.ALS(A1:A4;\">=0\")",
            "=AVERAGEIF(A1:A4,\">=0\")",
            0.5,
        ),
        (
            "=GEMIDDELDEN.ALS(A1:A4;A1:A4;\">=0\")",
            "=AVERAGEIFS(A1:A4,A1:A4,\">=0\")",
            0.5,
        ),
        (
            "=MAX.ALS.VOORWAARDEN(A1:A4;A1:A4;\">=0\")",
            "=MAXIFS(A1:A4,A1:A4,\">=0\")",
            1.0,
        ),
        (
            "=MIN.ALS.VOORWAARDEN(A1:A4;A1:A4;\">=0\")",
            "=MINIFS(A1:A4,A1:A4,\">=0\")",
            0.0,
        ),
        (
            "=WERKDAG(DATUM(2014;11;1);5)",
            "=WORKDAY(DATE(2014,11,1),5)",
            41950.0,
        ),
        (
            "=WERKDAG.INTL(DATUM(2014;11;1);5)",
            "=WORKDAY.INTL(DATE(2014,11,1),5)",
            41950.0,
        ),
        (
            "=NETTO.WERKDAGEN(DATUM(2014;11;1);DATUM(2014;11;9))",
            "=NETWORKDAYS(DATE(2014,11,1),DATE(2014,11,9))",
            5.0,
        ),
        (
            "=NETWERKDAGEN.INTL(DATUM(2014;11;1);DATUM(2014;11;9))",
            "=NETWORKDAYS.INTL(DATE(2014,11,1),DATE(2014,11,9))",
            5.0,
        ),
        ("=GGD(12;B2)", "=GCD(12,B2)", 4.0),
        ("=KGV(4;B1)", "=LCM(4,B1)", 4.0),
        (
            "=INTEGER((TIJD(8;34;0)-TIJD(7;45;0))*1440)",
            "=INT((TIME(8,34,0)-TIME(7,45,0))*1440)",
            49.0,
        ),
        ("=GEHEEL(8,94-8;2)", "=TRUNC(8.94-8,2)", 0.94),
        (
            "=AFRONDEN.NAAR.BENEDEN(8,94-8;2)",
            "=ROUNDDOWN(8.94-8,2)",
            0.94,
        ),
        (
            "=AFRONDEN.NAAR.BOVEN((1,1-1)*10;0)",
            "=ROUNDUP((1.1-1)*10,0)",
            1.0,
        ),
        ("=ALS(0,1*3=0,3;1;2)", "=IF(0.1*3=0.3,1,2)", 1.0),
        ("=ALS(0,1*3>0,3;1;2)", "=IF(0.1*3>0.3,1,2)", 2.0),
        ("=GEMIDDELDE(1;)", "=AVERAGE(1,)", 0.5),
        ("=MEDIAAN(1;)", "=MEDIAN(1,)", 0.5),
        ("=MIN(5;)", "=MIN(5,)", 0.0),
        ("=AANTAL(1;)", "=COUNT(1,)", 2.0),
    ] {
        enter(&mut workbook, "D1", dutch);
        assert_eq!(english(&workbook, "D1"), stored);
        assert_eq!(shown(&workbook, "D1"), dutch);
        let cell = workbook.sheet(SHEET).unwrap().cell(at("D1")).unwrap();
        match &cell.value {
            CellValue::Number { value } => {
                assert!((value - expected).abs() < 1e-9, "{dutch}: {value}");
            }
            other => panic!("{dutch}: {other:?}"),
        }
    }
}
