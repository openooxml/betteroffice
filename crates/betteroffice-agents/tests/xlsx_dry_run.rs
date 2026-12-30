use betteroffice_agents::xlsx::DryRun;
use betteroffice_agents::{XlsxAgentWorkbook, attach_xlsx};
use betteroffice_xlsx::{
    Cell, CellRange, CellRef, CellValue, EditHistory, EditRequest, EditSource, EditStep, Op, Sheet,
    SheetId, Workbook, WorkbookModel,
};
use serde_json::{Value, json};

fn book() -> XlsxAgentWorkbook {
    let model = WorkbookModel {
        sheets: vec![Sheet::new("Data"), Sheet::new("Sum")],
        ..Default::default()
    };
    let mut book = attach_xlsx(Workbook::from_model(model).unwrap());
    for (sheet, at, input) in [(0, "A1", "3"), (0, "B1", "=A1*2"), (1, "A1", "=Data!B1+1")] {
        let cell = CellRef::parse_a1(at).unwrap();
        book.workbook_mut()
            .edit_cell(SheetId(sheet), cell, input, Default::default())
            .unwrap();
    }
    book
}

fn target(book: &XlsxAgentWorkbook, a1: &str) -> Value {
    json!({ "sheetId": book.workbook().sheet_ids()[0], "range": { "kind": "a1", "a1": a1 } })
}

fn input(book: &XlsxAgentWorkbook, a1: &str, text: &str) -> Value {
    json!({ "op": "setCellInputs", "target": target(book, a1), "inputs": [[text]] })
}

fn steps(steps: Value) -> Vec<EditStep> {
    serde_json::from_value(steps).unwrap()
}

fn number(value: f64) -> CellValue {
    CellValue::Number { value }
}

#[test]
fn it_tells_what_applying_then_does_and_leaves_the_workbook() {
    let mut book = book();
    let file = book.export(None).unwrap();
    let version = book.workbook().version();
    let edits = steps(json!([
        input(&book, "A1", "500"),
        input(&book, "C1", "=A1+B1")
    ]));
    let dry = book.dry_run(edits.clone()).unwrap();
    assert!(dry.would_apply);
    assert_eq!(dry.base_version, version.to_string());
    let written: Vec<_> = dry
        .changes
        .iter()
        .map(|cell| {
            (
                cell.reference.as_str(),
                cell.input_before.as_str(),
                cell.input_after.as_str(),
            )
        })
        .collect();
    assert_eq!(
        written,
        [("sheet:0!A1", "3", "500"), ("sheet:0!C1", "", "=A1+B1")]
    );
    assert_eq!(dry.changes[1].value_after, number(1500.0));
    let moved: Vec<_> = dry
        .recalculated
        .iter()
        .map(|cell| {
            (
                cell.reference.as_str(),
                &cell.value_before,
                &cell.value_after,
            )
        })
        .collect();
    assert_eq!(
        moved,
        [
            ("sheet:0!B1", &number(6.0), &number(1000.0)),
            ("sheet:1!A1", &number(7.0), &number(1001.0)),
        ]
    );
    assert!(dry.circular.is_empty());
    assert_eq!(book.workbook().version(), version);
    assert_eq!(book.export(None).unwrap(), file);

    let request = EditRequest {
        expect_version: version,
        source: EditSource::Agent,
        history: EditHistory::Separate,
        calculation: Default::default(),
        steps: edits,
    };
    let applied = book.workbook_mut().apply_edits(&request).unwrap().unwrap();
    assert_eq!(applied.receipts, dry.receipts);
    let shown = |sheet: u32, a1: &str| {
        let sheet = book.workbook().model().sheet(SheetId(sheet)).unwrap();
        sheet
            .cell(CellRef::parse_a1(a1).unwrap())
            .unwrap()
            .value
            .clone()
    };
    for (cell, value) in [
        ((0, "B1"), 1000.0),
        ((0, "C1"), 1500.0),
        ((1, "A1"), 1001.0),
    ] {
        assert_eq!(shown(cell.0, cell.1), number(value));
    }
}

#[test]
fn a_refused_preview_does_not_allocate_a_sheet_id() {
    let mut book = book();
    let add = |name: &str| Op::AddSheet {
        name: name.into(),
        index: 2,
    };
    book.workbook_mut()
        .apply_ops(vec![add("Temporary")], Default::default())
        .unwrap();
    let guarded = json!([{ "op": "setCellInputs", "target": target(&book, "A1"),
        "inputs": [["4"]], "expect": { "cells": [[{ "displayText": "99" }]] } }]);
    assert!(book.dry_run(steps(guarded)).is_err());
    book.workbook_mut().undo(Default::default()).unwrap();
    book.workbook_mut()
        .apply_ops(vec![add("New")], Default::default())
        .unwrap();
    assert_eq!(book.anchor_at("New", "A1").unwrap().sheet, "sheet:2");
}

fn make_bold_like_b1(book: &mut XlsxAgentWorkbook, a1: &str) -> DryRun {
    let [bold, copied] = [
        json!({ "op": "patchStyle", "target": target(book, "B1"), "patch": { "bold": true } }),
        json!({ "op": "applyFormat", "source": target(book, "B1"), "target": target(book, a1) }),
    ];
    let request = json!({ "expectVersion": book.workbook().version(), "steps": [bold] });
    let request: EditRequest = serde_json::from_value(request).unwrap();
    book.workbook_mut().apply_edits(&request).unwrap().unwrap();
    book.dry_run(steps(json!([copied]))).unwrap()
}

#[test]
fn an_array_in_the_area_of_another_keeps_its_formula() {
    let mut model = book().workbook().model().clone();
    let at = |row| CellRef::new(row, 3);
    for row in [0, 1] {
        let formula = Cell {
            formula: Some("_xlfn.SEQUENCE(2)".into()),
            ..Default::default()
        };
        model.sheets[0].set_cell(at(row), formula);
        model.sheets[0].set_array_formula(at(row), CellRange::new(at(row), at(row + 1)));
    }
    let mut book = attach_xlsx(Workbook::from_model(model).unwrap());
    let dry = make_bold_like_b1(&mut book, "D2");
    let cell = &dry.changes[0];
    let formula = "=SEQUENCE(2)";
    assert_eq!(
        (&*cell.input_before, &*cell.input_after),
        (formula, formula)
    );
}

#[test]
fn a_cell_that_an_array_fills_has_no_input() {
    let mut model = book().workbook().model().clone();
    let cell = |formula: Option<&str>, value| Cell {
        formula: formula.map(String::from),
        value: number(value),
        ..Default::default()
    };
    let at = |row| CellRef::new(row, 3);
    let sheet = &mut model.sheets[0];
    sheet.set_cell(at(0), cell(Some("_xlfn.SEQUENCE(A1)"), 1.0));
    sheet.set_array_formula(at(0), CellRange::new(at(0), at(0)));
    sheet.set_cell(at(3), cell(None, 4.0));
    let mut book = Workbook::from_model(model).unwrap();
    book.recalculate_all(Default::default());
    let mut book = attach_xlsx(book);
    let dry = make_bold_like_b1(&mut book, "D2");
    let cell = &dry.changes[0];
    assert_eq!((&*cell.a1, &cell.value_before), ("D2", &number(2.0)));
    assert_eq!((&*cell.input_before, &*cell.input_after), ("", ""));
    let edits = steps(json!([input(&book, "D4", ""), input(&book, "A1", "4")]));
    let dry = book.dry_run(edits).unwrap();
    let cell = dry.changes.iter().find(|c| c.a1 == "D4").unwrap();
    assert_eq!(cell.input_before, "4");
    assert_eq!(cell.input_after, "");
    assert_eq!(cell.value_after, number(4.0));
}

#[test]
fn today_has_the_same_clock_as_the_batch() {
    let mut book = book();
    let edits = steps(json!([input(&book, "C1", "=TODAY()")]));
    let dry = book.dry_run(edits.clone()).unwrap();
    let request = EditRequest {
        expect_version: book.workbook().version(),
        source: EditSource::Agent,
        history: EditHistory::Separate,
        calculation: Default::default(),
        steps: edits,
    };
    book.workbook_mut().apply_edits(&request).unwrap().unwrap();
    let cell = book.workbook().model().sheets[0].cell(CellRef::new(0, 2));
    assert_eq!(dry.changes[0].value_after, cell.unwrap().value);
}

#[test]
fn renaming_a_table_header_lists_rewritten_formulas_as_writes() {
    let model = WorkbookModel {
        sheets: vec![Sheet::new("Data")],
        ..Default::default()
    };
    let mut book = attach_xlsx(Workbook::from_model(model).unwrap());
    for batch in [
        json!([{ "op": "setCellInputs", "target": target(&book, "A1:B2"),
            "inputs": [["Region", "Amount"], ["North", "10"]] }]),
        json!([{ "op": "addTable", "target": target(&book, "A1:B2"), "name": "Sales" }]),
        json!([input(&book, "D1", "=SUM(Sales[Amount])")]),
    ] {
        let request = json!({ "expectVersion": book.workbook().version(), "steps": batch });
        book.workbook_mut()
            .apply_edits(&serde_json::from_value(request).unwrap())
            .unwrap()
            .unwrap();
    }
    let edits = steps(json!([input(&book, "B1", "Betrag")]));
    let dry = book.dry_run(edits).unwrap();
    let written: Vec<_> = dry
        .changes
        .iter()
        .map(|c| (c.a1.as_str(), c.input_after.as_str()))
        .collect();
    assert_eq!(written, [("B1", "Betrag"), ("D1", "=SUM(Sales[Betrag])")]);
    assert!(dry.recalculated.is_empty());
}

#[test]
fn a_formula_that_reads_itself_is_named() {
    let book = book();
    let dry = book
        .dry_run(steps(json!([input(&book, "A1", "=B1")])))
        .unwrap();
    let mut circular = dry.circular;
    circular.sort_unstable();
    assert!(circular.contains(&"sheet:0!A1".to_owned()), "{circular:?}");
}

#[test]
fn nothing_to_change_and_refusals() {
    let book = book();
    let dry = book
        .dry_run(steps(json!([input(&book, "A1", "3")])))
        .unwrap();
    assert!(!dry.would_apply);
    assert!(dry.changes.is_empty() && dry.recalculated.is_empty());
    let guarded = json!([{ "op": "setCellInputs", "target": target(&book, "A1"),
        "inputs": [["4"]], "expect": { "cells": [[{ "displayText": "99" }]] } }]);
    let refused = book.dry_run(steps(guarded)).unwrap_err();
    assert_eq!(refused.code, "content-mismatch");
}
