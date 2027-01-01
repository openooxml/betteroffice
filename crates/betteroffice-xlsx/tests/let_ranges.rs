//! A formula whose range begins or ends in a name of its own `LET` or `LAMBDA`,
//! typed as people see it: without the prefixes a file keeps such names under.

use betteroffice_xlsx::{
    CalculationOptions, CellRef, CellValue, FormatConventions, ProposalEditInput, ProposalRequest,
    ProtectedSheets, Sheet, SheetId, Workbook, WorkbookModel,
};
use xlsx_model::DefinedName;
use xlsx_ops::Op;

const SHEET: SheetId = SheetId(0);
const OPTIONS: CalculationOptions = CalculationOptions { now_serial: None };

/// Each formula typed in English and in Dutch, as the file keeps it, and its value.
const FORMULAS: [(&str, &str, &str, f64); 7] = [
    (
        "=LET(last,B2,SUM(A1:last))",
        "=LET(last;B2;SOM(A1:last))",
        "_xlfn.LET(_xlpm.last,B2,SUM(A1:_xlpm.last))",
        10.0,
    ),
    (
        "=LET(first,A1,last,B2,SUM(first:last))",
        "=LET(first;A1;last;B2;SOM(first:last))",
        "_xlfn.LET(_xlpm.first,A1,_xlpm.last,B2,SUM(_xlpm.first:_xlpm.last))",
        10.0,
    ),
    (
        "=LET(first,B1,SUM(first:B2)*1.5)",
        "=LET(first;B1;SOM(first:B2)*1,5)",
        "_xlfn.LET(_xlpm.first,B1,SUM(_xlpm.first:B2)*1.5)",
        9.0,
    ),
    (
        "=LET(first,B1,LET(last,B2,SUM(first:last))+1.5)",
        "=LET(first;B1;LET(last;B2;SOM(first:last))+1,5)",
        "_xlfn.LET(_xlpm.first,B1,_xlfn.LET(_xlpm.last,B2,SUM(_xlpm.first:_xlpm.last))+1.5)",
        7.5,
    ),
    (
        "=SUM(MAP(A1:A2,B1:B2,LAMBDA(first,last,SUM(first:last))))",
        "=SOM(MAP(A1:A2;B1:B2;LAMBDA(first;last;SOM(first:last))))",
        concat!(
            "SUM(_xlfn.MAP(A1:A2,B1:B2,_xlfn.LAMBDA(_xlpm.first,_xlpm.last,",
            "SUM(_xlpm.first:_xlpm.last))))",
        ),
        10.0,
    ),
    (
        "=SUM(MAP(A1:B2,LAMBDA(c,COLUMNS(A1:c))))",
        "=SOM(MAP(A1:B2;LAMBDA(c;KOLOMMEN(A1:c))))",
        "SUM(_xlfn.MAP(A1:B2,_xlfn.LAMBDA(_xlpm.c,COLUMNS(A1:_xlpm.c))))",
        6.0,
    ),
    (
        "=REDUCE(0,A1:A2,LAMBDA(sum,c,sum+ROWS(A1:c)))",
        "=REDUCE(0;A1:A2;LAMBDA(sum;c;sum+RIJEN(A1:c)))",
        "_xlfn.REDUCE(0,A1:A2,_xlfn.LAMBDA(_xlpm.sum,_xlpm.c,_xlpm.sum+ROWS(A1:_xlpm.c)))",
        3.0,
    ),
];

fn at(a1: &str) -> CellRef {
    CellRef::parse_a1(a1).unwrap()
}

fn numbers() -> Workbook {
    let mut model = WorkbookModel::default();
    model.sheets.push(Sheet::new("Data"));
    let mut book = Workbook::from_model(model).unwrap();
    for (a1, input) in [("A1", "1"), ("B1", "2"), ("A2", "3"), ("B2", "4")] {
        book.edit_cell(SHEET, at(a1), input, OPTIONS).unwrap();
    }
    book
}

fn conventions(formula_locale: Option<&str>) -> FormatConventions {
    FormatConventions {
        formula_locale: formula_locale.map(Into::into),
        ..Default::default()
    }
}

fn type_in(book: &mut Workbook, a1: &str, input: &str, formula_locale: Option<&str>) {
    let refuse = ProtectedSheets::Refuse;
    let conventions = conventions(formula_locale);
    book.edit_cell_with_separators(SHEET, at(a1), input, OPTIONS, refuse, &conventions)
        .unwrap();
}

fn held(book: &Workbook, a1: &str) -> (Option<String>, CellValue) {
    let cell = book.sheet(SHEET).unwrap().cell(at(a1)).unwrap();
    (cell.formula.clone(), cell.value.clone())
}

fn shown(book: &Workbook, a1: &str, formula_locale: Option<&str>) -> String {
    let range = betteroffice_xlsx::CellRange::new(at(a1), at(a1));
    let conventions = conventions(formula_locale);
    let json = book
        .range_cells_json_with_separators(SHEET, range, Some(&conventions))
        .unwrap();
    let cells: serde_json::Value = serde_json::from_str(&json).unwrap();
    cells[0][0]["input"].as_str().unwrap().to_owned()
}

#[test]
fn a_range_with_a_name_of_the_formula_is_typed_as_it_is_shown() {
    for (english, dutch, stored, value) in FORMULAS {
        for (typed, formula_locale) in [(english, None), (dutch, Some("nl"))] {
            let mut book = numbers();
            type_in(&mut book, "D1", typed, formula_locale);
            let expected = (Some(stored.to_owned()), CellValue::Number { value });
            assert_eq!(held(&book, "D1"), expected, "{typed}");
            assert_eq!(shown(&book, "D1", None), english, "{typed}");
            assert_eq!(shown(&book, "D1", Some("nl")), dutch, "{typed}");
        }
    }
}

#[test]
fn an_unchanged_entry_changes_nothing_and_a_changed_letter_keeps_the_formula() {
    for (english, dutch, stored, _) in FORMULAS {
        let mut book = numbers();
        type_in(&mut book, "D1", english, None);
        let bytes = book.save().unwrap();
        for (typed, formula_locale) in [(english, None), (dutch, Some("nl"))] {
            let mut opened = Workbook::open(&bytes).unwrap();
            assert_eq!(held(&opened, "D1").0.as_deref(), Some(stored));
            type_in(&mut opened, "D1", typed, formula_locale);
            assert!(!opened.can_undo(), "{typed}");
            assert!(opened.save().unwrap() == bytes, "{typed}");
            type_in(&mut opened, "D1", &format!("{typed}+1"), formula_locale);
            let changed = held(&opened, "D1").0;
            assert_eq!(changed, Some(format!("{stored}+1")), "{typed}");
        }
    }
}

#[test]
fn only_a_name_of_the_formula_ends_a_range() {
    let mut model = WorkbookModel::default();
    for name in ["Data", "Jan", "Q2 Sales"] {
        model.sheets.push(Sheet::new(name));
    }
    model.defined_names.push(DefinedName {
        name: "last".into(),
        formula: "Data!$A$1".into(),
        local_sheet: None,
        hidden: false,
    });
    let mut book = Workbook::from_model(model).unwrap();
    for typed in [
        "=SUM(A1:last)",
        "=SUM(A1:nothing)",
        "=LET(x,B2,SUM(A1:y))",
        "=LET(A1,B2,SUM(first:A1))",
        "=LET(x,B2,SUM(A1:x)",
        // no name begins with a digit of any kind
        "=LET(²,1,²)",
        "=LET(１,B2,SUM(A1:１))",
        "=LAMBDA(½,½)",
        // a sheet that shares its name with a name of the formula
        "=LET(Jan,1,SUM(Jan:'Q2 Sales'!A1))",
        "=LET(Jan,1,SUM(Jan:Data!A1))",
    ] {
        type_in(&mut book, "D1", typed, None);
        let text = CellValue::Text {
            value: typed.into(),
        };
        assert_eq!(held(&book, "D1"), (None, text), "{typed}");
    }
    type_in(&mut book, "D1", "=LET(last,B2,COLUMNS(A1:last))", None);
    assert_eq!(held(&book, "D1").1, CellValue::Number { value: 2.0 });
    // two names that are columns too name the columns
    type_in(&mut book, "D1", "=LET(x,A1,y,B2,COLUMNS(x:y))", None);
    let columns = "LET(x,A1,y,B2,COLUMNS(x:y))".to_owned();
    let expected = (Some(columns), CellValue::Number { value: 2.0 });
    assert_eq!(held(&book, "D1"), expected);
}

#[test]
fn a_proposed_formula_is_accepted_or_named_stale_after_a_shift() {
    let input = "=LET(last,B2,SUM(A1:last))";
    for shift in [false, true] {
        let mut book = numbers();
        let request = ProposalRequest {
            agent_id: "agent".into(),
            note: None,
            edits: vec![ProposalEditInput {
                sheet: SHEET,
                cell: at("D1"),
                input: input.into(),
                number_format: None,
            }],
        };
        let proposal = book.propose(request, OPTIONS).unwrap();
        if shift {
            let insert = Op::InsertRows {
                sheet: SHEET,
                at: 0,
                count: 1,
            };
            book.apply_ops(vec![insert], OPTIONS).unwrap();
            assert_eq!(book.proposals()[0].edits[0].stale, Some(true));
            assert!(book.accept_proposal(&proposal.id, false, OPTIONS).is_err());
        } else {
            book.accept_proposal(&proposal.id, false, OPTIONS).unwrap();
            assert_eq!(held(&book, "D1").1, CellValue::Number { value: 10.0 });
        }
    }
}
