//! hiding rows and moving an active filter recalculate the totals that leave
//! hidden rows out.

use betteroffice_xlsx::{
    CalculationOptions, Cell, CellRef, CellValue, EditRequest, Sheet, SheetId, Workbook,
    WorkbookModel,
};
use serde_json::json;
use xlsx_model::{AutoFilter, CellRange};
use xlsx_ops::Op;

fn book() -> Workbook {
    let mut sheet = Sheet::new("Data");
    for row in 1..5 {
        let value = CellValue::Number {
            value: f64::from(row),
        };
        let cell = Cell {
            value,
            ..Cell::default()
        };
        sheet.set_cell(CellRef::new(row, 0), cell);
    }
    for (row, formula) in [(9, "SUBTOTAL(9,A2:A5)"), (10, "SUBTOTAL(109,A2:A5)")] {
        let cell = Cell {
            formula: Some(formula.into()),
            ..Cell::default()
        };
        sheet.set_cell(CellRef::new(row, 0), cell);
    }
    sheet.auto_filter = Some(AutoFilter {
        range: CellRange::parse_a1("A1:A3").unwrap(),
        raw_xml: Some(
            r#"<autoFilter ref="A1:A3"><filterColumn colId="0"><filters><filter val="1"/></filters></filterColumn></autoFilter>"#
                .into(),
        ),
        source_count: 1,
        filter_columns: vec![0],
        has_sort_state: false,
    });
    let model = WorkbookModel {
        sheets: vec![sheet],
        ..WorkbookModel::default()
    };
    let mut book = Workbook::from_model(model).unwrap();
    book.recalculate_all(CalculationOptions::default());
    book
}

fn totals(book: &Workbook) -> [f64; 2] {
    [9, 10].map(|row| {
        let sheet = &book.model().sheets[0];
        match sheet.cell(CellRef::new(row, 0)).unwrap().value {
            CellValue::Number { value } => value,
            ref other => panic!("{other:?}"),
        }
    })
}

#[test]
fn totals_follow_hidden_rows_and_the_filter() {
    let mut book = book();
    let options = CalculationOptions::default;
    assert_eq!(totals(&book), [10.0, 10.0]);
    let hide = Op::SetRowVisibility {
        sheet: SheetId(0),
        row: 3,
        hidden: true,
    };
    book.apply_ops(vec![hide], options()).unwrap();
    assert_eq!(totals(&book), [10.0, 7.0]);
    let extend = Op::SetAutoFilter {
        sheet: SheetId(0),
        range: Some(CellRange::parse_a1("A1:A5").unwrap()),
    };
    book.apply_ops(vec![extend], options()).unwrap();
    assert_eq!(totals(&book), [7.0, 7.0]);
    book.undo(options()).unwrap();
    assert_eq!(totals(&book), [10.0, 7.0]);
    book.redo(options()).unwrap();
    assert_eq!(totals(&book), [7.0, 7.0]);
    let rename = Op::RenameSheet {
        sheet: SheetId(0),
        name: "Other".into(),
    };
    let shorten = Op::SetAutoFilter {
        sheet: SheetId(0),
        range: Some(CellRange::parse_a1("A1:A3").unwrap()),
    };
    book.apply_ops(vec![rename, shorten], options()).unwrap();
    assert_eq!(totals(&book), [10.0, 7.0]);
    book.undo(options()).unwrap();
    assert_eq!(totals(&book), [7.0, 7.0]);
    let clear = Op::SetAutoFilter {
        sheet: SheetId(0),
        range: None,
    };
    book.apply_ops(vec![clear], options()).unwrap();
    assert_eq!(totals(&book), [10.0, 7.0]);
}

/// the total stands on a sheet the batch does not touch.
#[test]
fn a_filter_cleared_in_an_edit_batch_recalculates() {
    let mut model = book().model().clone();
    model.sheets[0].row_heights.insert(2, 0.0);
    let mut sheet = Sheet::new("Totals");
    let cell = Cell {
        formula: Some("SUBTOTAL(9,Data!A2:A5)".into()),
        ..Cell::default()
    };
    sheet.set_cell(CellRef::new(0, 0), cell);
    model.sheets.push(sheet);
    let mut book = Workbook::from_model(model).unwrap();
    book.recalculate_all(CalculationOptions::default());
    let total = |book: &Workbook| {
        let sheet = &book.model().sheets[1];
        sheet.cell(CellRef::new(0, 0)).unwrap().value.clone()
    };
    assert_eq!(total(&book), CellValue::Number { value: 8.0 });
    let target = json!({ "sheetId": "sheet:0", "range": { "kind": "a1", "a1": "A1:A3" } });
    let request: EditRequest = serde_json::from_value(json!({
        "expectVersion": book.version(),
        "steps": [{ "op": "setAutoFilter", "target": target, "enabled": false }],
    }))
    .unwrap();
    let preview = book.preview_edits(&request).unwrap().unwrap();
    assert_eq!(preview.recalculated.len(), 2);
    book.apply_edits(&request).unwrap().unwrap();
    assert_eq!(total(&book), CellValue::Number { value: 10.0 });
}
