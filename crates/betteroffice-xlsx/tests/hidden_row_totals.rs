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
    // the filter stands over other rows, and is on
    book.apply_ops(vec![hide], options()).unwrap();
    assert_eq!(totals(&book), [7.0, 7.0]);
    let filter = |range: Option<&str>| Op::SetAutoFilter {
        sheet: SheetId(0),
        range: range.map(|range| CellRange::parse_a1(range).unwrap()),
    };
    book.apply_ops(vec![filter(Some("A1:A5"))], options())
        .unwrap();
    assert_eq!(totals(&book), [7.0, 7.0]);
    book.apply_ops(vec![filter(None)], options()).unwrap();
    assert_eq!(totals(&book), [10.0, 7.0]);
    book.undo(options()).unwrap();
    assert_eq!(totals(&book), [7.0, 7.0]);
    book.redo(options()).unwrap();
    assert_eq!(totals(&book), [10.0, 7.0]);
    book.undo(options()).unwrap();
    let rename = Op::RenameSheet {
        sheet: SheetId(0),
        name: "Other".into(),
    };
    book.apply_ops(vec![rename, filter(None)], options())
        .unwrap();
    assert_eq!(totals(&book), [10.0, 7.0]);
    book.undo(options()).unwrap();
    assert_eq!(totals(&book), [7.0, 7.0]);
}

#[test]
fn a_filter_on_one_sheet_leaves_the_totals_of_another_alone() {
    for filtered in [0, 1] {
        let mut model = book().model().clone();
        model.sheets[0].row_heights.insert(3, 0.0);
        let mut other = model.sheets[0].clone();
        other.name = "Other".into();
        model.sheets.push(other);
        model.sheets[1 - filtered].auto_filter = None;
        let mut book = Workbook::from_model(model).unwrap();
        book.recalculate_all(CalculationOptions::default());
        let total = |sheet: usize| {
            let cell = book.model().sheets[sheet].cell(CellRef::new(9, 0));
            cell.unwrap().value.clone()
        };
        assert_eq!(total(filtered), CellValue::Number { value: 7.0 });
        assert_eq!(total(1 - filtered), CellValue::Number { value: 10.0 });
    }
}

#[test]
fn totals_follow_a_filter_that_a_colleague_clears() {
    let mut model = book().model().clone();
    model.sheets[0].row_heights.insert(3, 0.0);
    let options = CalculationOptions::default;
    let share = |id| Workbook::from_model_collaborative(model.clone(), id).unwrap();
    let (mut mine, mut theirs) = (share(7), share(8));
    for book in [&mut mine, &mut theirs] {
        book.recalculate_all(options());
        assert_eq!(totals(book), [7.0, 7.0]);
    }
    let clear = Op::SetAutoFilter {
        sheet: SheetId(0),
        range: None,
    };
    theirs.apply_ops(vec![clear], options()).unwrap();
    assert_eq!(totals(&theirs), [10.0, 7.0]);
    let state = theirs.try_encode_state_as_update_v1().unwrap();
    mine.apply_update_v1(&state, options()).unwrap();
    assert_eq!(totals(&mine), [10.0, 7.0]);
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

/// A file whose table has a filter on: its total leaves out the rows the filter hides, also after
/// an edit, and the saved file and a restored one still know the filter.
#[test]
fn totals_under_a_filtered_table_leave_out_its_hidden_rows() {
    let mut model = WorkbookModel::default();
    let mut sheet = Sheet::new("Data");
    let mut put = |row: u32, value: CellValue, formula: Option<&str>| {
        let formula = formula.map(str::to_owned);
        let cell = Cell {
            value,
            formula,
            ..Cell::default()
        };
        sheet.set_cell(CellRef::new(row, 0), cell);
    };
    let text = CellValue::Text {
        value: "Amount".into(),
    };
    put(0, text, None);
    for row in 1..5 {
        let value = f64::from(row);
        put(row, CellValue::Number { value }, None);
    }
    put(9, CellValue::Empty, Some("SUBTOTAL(9,Sales[Amount])"));
    put(10, CellValue::Empty, Some("SUBTOTAL(109,Sales[Amount])"));
    sheet.row_heights.insert(3, 0.0);
    model.sheets.push(sheet);
    let options = CalculationOptions::default;
    let mut book = Workbook::from_model(model).unwrap();
    let add = Op::AddTable {
        sheet: SheetId(0),
        range: CellRange::parse_a1("A1:A5").unwrap(),
        name: "Sales".into(),
        header_row: true,
        totals_row: false,
        style: None,
    };
    book.apply_ops(vec![add], options()).unwrap();
    let mut parts = ooxml_opc::unzip_parts(&book.save().unwrap()).unwrap();
    let (_, part) = parts
        .iter_mut()
        .find(|(path, _)| path.starts_with("xl/tables/"))
        .unwrap();
    let plain = String::from_utf8(part.clone()).unwrap();
    let chosen = r#"<autoFilter ref="A1:A5"><filterColumn colId="0"><filters><filter val="1"/><filter val="2"/><filter val="4"/></filters></filterColumn></autoFilter>"#;
    let filtered = plain.replacen(r#"<autoFilter ref="A1:A5"/>"#, chosen, 1);
    assert_ne!(filtered, plain);
    *part = filtered.into_bytes();

    let file = ooxml_opc::rezip_parts(&parts).unwrap();
    let mut book = Workbook::open(&file).unwrap();
    assert!(book.model().tables[0].filtered);
    book.recalculate_all(options());
    assert_eq!(totals(&book), [7.0, 7.0]);

    // a shared workbook does not hold the filter: everybody reads it from the file
    let marked = Workbook::open(&file).unwrap().model().clone();
    let mut plain = marked.clone();
    plain.tables[0].filtered = false;
    let share = |model: &WorkbookModel| {
        let book = Workbook::from_model_collaborative(model.clone(), 7).unwrap();
        book.try_encode_state_as_update_v1().unwrap()
    };
    assert_eq!(share(&marked), share(&plain));
    let mut opened = Workbook::open_collaborative(&file, 8).unwrap();
    let mut without = Workbook::from_model_collaborative(plain, 9).unwrap();
    let state = opened.try_encode_state_as_update_v1().unwrap();
    without.apply_update_v1(&state, options()).unwrap();
    let state = without.try_encode_state_as_update_v1().unwrap();
    opened.apply_update_v1(&state, options()).unwrap();
    assert!(opened.model().tables[0].filtered);
    book.edit_cell(SheetId(0), CellRef::new(1, 0), "11", options())
        .unwrap();
    assert_eq!(totals(&book), [17.0, 17.0]);
    let mut reopened = Workbook::open(&book.save().unwrap()).unwrap();
    assert!(reopened.model().tables[0].filtered);
    reopened.recalculate_all(options());
    assert_eq!(totals(&reopened), [17.0, 17.0]);
}
