use std::sync::{Arc, Mutex};

use betteroffice_xlsx::{
    Cell, CellRef, CellValue, DryRunOptions, EditFailureCode, EditRequest, Sheet, Workbook,
    WorkbookModel,
};
use serde_json::{Value, json};
use xlsx_model::ErrorValue;

fn cell(address: &str) -> CellRef {
    CellRef::parse_a1(address).unwrap()
}

fn put(sheet: &mut Sheet, address: &str, value: CellValue, formula: Option<&str>) {
    sheet.set_cell(
        cell(address),
        Cell {
            value,
            formula: formula.map(str::to_owned),
            style: None,
        },
    );
}

fn number(value: f64) -> CellValue {
    CellValue::Number { value }
}

fn model() -> WorkbookModel {
    let mut sheet = Sheet::new("Data");
    put(&mut sheet, "A1", number(10.0), None);
    put(&mut sheet, "A2", number(5.0), None);
    put(&mut sheet, "B1", number(15.0), Some("SUM(A1:A2)"));
    put(&mut sheet, "D1", number(10.0), Some("100/A1"));
    put(&mut sheet, "E1", number(20.0), Some("A1*2"));
    let mut model = WorkbookModel::default();
    model.sheets.push(sheet);
    model
}

fn standalone() -> Workbook {
    Workbook::from_model(model()).unwrap()
}

fn request(workbook: &Workbook, steps: Value) -> EditRequest {
    serde_json::from_value(json!({ "expectVersion": workbook.version(), "steps": steps })).unwrap()
}

fn target(a1: &str) -> Value {
    json!({ "sheetId": "sheet:0", "range": { "kind": "a1", "a1": a1 } })
}

fn set(a1: &str, input: &str) -> Value {
    json!({ "op": "setCellInputs", "target": target(a1), "inputs": [[input]] })
}

fn display(workbook: &Workbook, a1: &str) -> String {
    let read = workbook
        .read_cells(&serde_json::from_value(json!({ "ranges": [target(a1)] })).unwrap())
        .unwrap()
        .unwrap();
    read.ranges[0].cells[0][0].display_text.clone()
}

#[test]
fn a_dry_run_predicts_what_apply_does() {
    let mut workbook = standalone();
    let request = request(&workbook, json!([set("A1", "0")]));
    let dry = workbook
        .dry_run(&request, &DryRunOptions::default())
        .unwrap()
        .unwrap();
    assert!(dry.would_apply);
    assert_eq!(dry.steps[0].matches, 1);
    assert_eq!(dry.steps[0].changes[0].before, "10");
    assert_eq!(dry.steps[0].changes[0].after, "0");
    let calculation = dry.calculation.clone().unwrap();
    assert_eq!(calculation.new_errors.len(), 1);
    assert_eq!(calculation.new_errors[0].cell.a1, "D1");
    assert_eq!(calculation.new_errors[0].error, ErrorValue::Div0);
    assert_eq!(dry.affected.len(), 1);

    let applied = workbook.apply_edits(&request).unwrap().unwrap();
    assert_eq!(applied.base_version, dry.base_version);
    assert_eq!(applied.calculation, calculation.changes);
    for change in dry
        .steps
        .iter()
        .flat_map(|step| &step.changes)
        .map(|change| (&change.anchor.a1, &change.after))
    {
        assert_eq!(&display(&workbook, change.0), change.1);
    }
    assert_eq!(display(&workbook, "D1"), "#DIV/0!");
}

#[test]
fn text_turning_dependents_into_value_errors_is_listed() {
    let workbook = standalone();
    let request = request(&workbook, json!([set("A1", "abc")]));
    let dry = workbook
        .dry_run(&request, &DryRunOptions::default())
        .unwrap()
        .unwrap();
    let errors = dry.calculation.unwrap().new_errors;
    assert!(
        errors
            .iter()
            .any(|error| error.cell.a1 == "E1" && error.error == ErrorValue::Value),
        "{errors:?}"
    );
}

#[test]
fn a_dry_run_leaves_version_history_and_state_alone() {
    let workbook = standalone();
    let version = workbook.version();
    let depth = workbook.history_state().undo_depth;
    let state = workbook.encode_state_as_update_v1();
    let request = request(&workbook, json!([set("A1", "0")]));
    workbook
        .dry_run(&request, &DryRunOptions::default())
        .unwrap()
        .unwrap();
    assert_eq!(workbook.version(), version);
    assert_eq!(workbook.history_state().undo_depth, depth);
    assert_eq!(workbook.encode_state_as_update_v1(), state);
    assert_eq!(display(&workbook, "A1"), "10");
    assert_eq!(display(&workbook, "D1"), "10");
}

#[test]
fn a_dry_run_sends_collaborators_nothing() {
    let bytes = xlsx_parse::serialize_workbook(&model())
        .map(|parts| ooxml_opc::rezip_parts(&parts).unwrap())
        .unwrap();
    let workbook = Workbook::open_collaborative(&bytes, 7).unwrap();
    let events = Arc::new(Mutex::new(Vec::new()));
    let observed = Arc::clone(&events);
    let _subscription = workbook
        .observe_update_v1(move |event| observed.lock().unwrap().push(event.update.len()))
        .unwrap();
    let version = workbook.version();
    let state = workbook.encode_state_as_update_v1();
    let request = request(&workbook, json!([set("A1", "0")]));
    let dry = workbook
        .dry_run(&request, &DryRunOptions::default())
        .unwrap()
        .unwrap();
    assert!(dry.would_apply);
    assert!(events.lock().unwrap().is_empty());
    assert_eq!(workbook.version(), version);
    assert_eq!(workbook.encode_state_as_update_v1(), state);
}

fn replace_workbook(cells: u32) -> Workbook {
    let mut sheet = Sheet::new("Data");
    for row in 1..=cells {
        put(
            &mut sheet,
            &format!("A{row}"),
            CellValue::Text {
                value: "foo bar".into(),
            },
            None,
        );
    }
    let mut model = WorkbookModel::default();
    model.sheets.push(sheet);
    Workbook::from_model(model).unwrap()
}

fn replace(max_matches: Option<u32>) -> Value {
    json!({
        "op": "replaceText",
        "target": target("A1:A100"),
        "query": "foo",
        "replacement": "baz",
        "maxMatches": max_matches,
    })
}

#[test]
fn a_replace_over_max_matches_is_refused_with_the_count() {
    let mut workbook = replace_workbook(40);
    let version = workbook.version();
    let request = request(&workbook, json!([replace(Some(5))]));
    let refusal = workbook
        .dry_run(&request, &DryRunOptions::default())
        .unwrap()
        .unwrap_err();
    assert_eq!(refusal.failure.code, EditFailureCode::LimitExceeded);
    assert!(refusal.failure.message.contains("matches 40 places"));
    assert_eq!(refusal.failure.step_index, Some(0));
    let refusal = workbook.apply_edits(&request).unwrap().unwrap_err();
    assert_eq!(refusal.failure.code, EditFailureCode::LimitExceeded);
    assert_eq!(workbook.version(), version);
    assert_eq!(display(&workbook, "A1"), "foo bar");
}

#[test]
fn replace_steps_count_matches_and_cap_their_changes() {
    let workbook = replace_workbook(40);
    let request = request(&workbook, json!([replace(Some(40))]));
    let options = DryRunOptions {
        max_changes: 3,
        ..DryRunOptions::default()
    };
    let dry = workbook.dry_run(&request, &options).unwrap().unwrap();
    let step = &dry.steps[0];
    assert_eq!(step.matches, 40);
    assert_eq!(step.changes.len(), 3);
    assert!(step.truncated);
    assert_eq!(step.changes[0].after, "baz bar");
}

#[test]
fn options_switch_parts_off() {
    let workbook = standalone();
    let request = request(&workbook, json!([set("A1", "0")]));
    let options = DryRunOptions {
        text: false,
        calculation: false,
        ..DryRunOptions::default()
    };
    let dry = workbook.dry_run(&request, &options).unwrap().unwrap();
    assert!(dry.calculation.is_none());
    assert!(dry.save_report.is_none());
    assert!(dry.steps[0].changes.is_empty());
    assert_eq!(dry.steps[0].matches, 1);
}
