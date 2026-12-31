//! `[0]!Name` is the workbook's own name: index 0 stands for the file itself.

use xlsx_calc::{rebuild_and_recalc_all, recalc_after};
use xlsx_model::{Cell, CellProvider, CellRef, CellValue, DefinedName, Sheet, SheetId, Workbook};

const SHEET: SheetId = SheetId(0);

fn at(a1: &str) -> CellRef {
    CellRef::parse_a1(a1).unwrap()
}

fn number(value: f64) -> CellValue {
    CellValue::Number { value }
}

/// `Rate` is A1 for the workbook and A2 for this sheet; every formula was saved as 99.
fn book(formulas: &[(&str, &str)]) -> Workbook {
    let mut sheet = Sheet::new("Data");
    for (a1, value) in [("A1", 5.0), ("A2", 70.0)] {
        sheet.set_cell(
            at(a1),
            Cell {
                value: number(value),
                ..Cell::default()
            },
        );
    }
    for (a1, formula) in formulas {
        sheet.set_cell(
            at(a1),
            Cell {
                value: number(99.0),
                formula: Some((*formula).to_owned()),
                ..Cell::default()
            },
        );
    }
    let name = |name: &str, formula: &str, local_sheet| DefinedName {
        name: name.to_owned(),
        formula: formula.to_owned(),
        local_sheet,
        hidden: false,
    };
    Workbook {
        sheets: vec![sheet],
        defined_names: vec![
            name("Rate", "Data!$A$1", None),
            name("Rate", "Data!$A$2", Some(SHEET)),
            name("Both", "Data!$A$1:$A$2", None),
            name("Doubled", "[0]!Rate*2", None),
            name("Circle", "[0]!Circle+1", None),
            name("Parts", "Data!$A$1,Data!$A$2", None),
            name("\u{c9}", "Data!$A$1", None),
            name("Web", "WEBSERVICE(\"https://example.com\")", None),
            name("Linked", "'[1]Other'!$A$1", None),
            name("Program", "MYPROGRAM(Data!$A$1)", None),
        ],
        ..Workbook::default()
    }
}

#[test]
fn a_name_of_the_workbook_itself_is_calculated_and_follows_an_edit() {
    let formulas = [
        ("C1", "[0]!Rate", 5.0, 6.0),
        ("C2", "[0]!rAtE*10+Rate", 120.0, 130.0),
        ("C3", "SUM([0]!Both)", 75.0, 76.0),
        ("C4", "Doubled", 10.0, 12.0),
        ("C5", "IF(A1=5,[0]!Rate,-1)", 5.0, -1.0),
        ("C6", "LET(Rate,3,[0]!Rate+Rate)", 8.0, 9.0),
        ("C7", "C1+1", 6.0, 7.0),
    ];
    let mut wb = book(&formulas.map(|(a1, formula, ..)| (a1, formula)));
    let (mut graph, _) = rebuild_and_recalc_all(&mut wb, None);
    for (a1, formula, before, _) in formulas {
        assert_eq!(wb.value(SHEET, at(a1)), number(before), "{formula}");
    }
    let mut cell = wb.sheets[0].cell(at("A1")).unwrap().clone();
    cell.value = number(6.0);
    wb.sheets[0].set_cell(at("A1"), cell);
    recalc_after(&mut wb, &mut graph, &[(SHEET, at("A1"))], None);
    for (a1, formula, _, after) in formulas {
        assert_eq!(wb.value(SHEET, at(a1)), number(after), "{formula} after");
    }
}

/// The first four name something the workbook itself has not, or not readable;
/// the others are no names of this workbook at all.
#[test]
fn what_is_no_readable_name_of_the_workbook_keeps_its_saved_result() {
    let formulas = [
        "[0]!Nothing",
        "IFERROR([0]!Nothing,0)",
        "SUM([0]!Parts)",
        "ROWS([0]!Parts)",
        "[0]!\u{e9}",
        "[0]!Circle",
        "[0]!MyFunction(A1)",
        "[0]!A1",
        "[0]!Rate:[0]!Both",
        "[1]!Rate",
        "[10]!Rate",
    ];
    for formula in formulas {
        let mut wb = book(&[("C1", formula)]);
        let (mut graph, _) = rebuild_and_recalc_all(&mut wb, None);
        recalc_after(&mut wb, &mut graph, &[(SHEET, at("A1"))], None);
        assert_eq!(wb.value(SHEET, at("C1")), number(99.0), "{formula}");
    }
}

#[test]
fn a_name_whose_content_cannot_be_calculated_answers_as_it_does_without_the_workbook() {
    for name in ["Web", "Linked", "Program"] {
        let prefixed = format!("[0]!{name}");
        let mut wb = book(&[("C1", name), ("C2", &prefixed)]);
        let (_, result) = rebuild_and_recalc_all(&mut wb, None);
        let [bare, own] = ["C1", "C2"].map(|a1| {
            let listed = result
                .unevaluated_cells
                .iter()
                .find(|cell| cell.cell == at(a1));
            let functions = listed.map(|cell| cell.functions.clone());
            (wb.value(SHEET, at(a1)), functions)
        });
        assert_eq!(bare, own, "{name}");
        assert_eq!(own.0, number(99.0), "{name}");
    }
}
