//! Pins the engine JSON of proposals, stale acceptances and edit outcomes.

use std::path::Path;

use xlsx_engine::Session;
use xlsx_model::{Cell, CellRef, CellValue, Sheet, Workbook as WorkbookModel};

fn golden(name: &str, actual: &str) {
    let path = Path::new(env!("CARGO_MANIFEST_DIR"))
        .join("tests/golden")
        .join(format!("{name}.json"));
    if std::env::var_os("UPDATE_GOLDEN").is_some() {
        std::fs::write(&path, actual).unwrap();
        return;
    }
    let expected = std::fs::read_to_string(&path).unwrap();
    assert_eq!(actual, expected, "{name}");
}

fn session() -> Session {
    let mut sheet = Sheet::new("Data");
    sheet.set_cell(
        CellRef::parse_a1("A1").unwrap(),
        Cell {
            value: CellValue::Text {
                value: "Hello".into(),
            },
            ..Cell::default()
        },
    );
    let mut model = WorkbookModel::default();
    model.sheets.push(sheet);
    let parts = xlsx_parse::serialize_workbook(&model).unwrap();
    Session::open(&ooxml_opc::rezip_parts(&parts).unwrap(), None).unwrap()
}

#[test]
fn proposal_wire() {
    let mut session = session();
    let proposal = session
        .propose_json(
            r#"{"agentId":"agent","note":"why","edits":[{"sheet":0,"row":0,"col":0,"input":"new"},{"sheet":0,"row":1,"col":0,"input":"2"}]}"#,
            None,
        )
        .unwrap();
    golden("proposal", &proposal);
    golden("proposal_list", &session.list_proposals_json().unwrap());

    session
        .edit_cell_json(r#"{"sheet":0,"row":0,"col":0,"input":"moved"}"#, None)
        .unwrap();
    golden(
        "proposal_list_stale",
        &session.list_proposals_json().unwrap(),
    );
    let stale = session
        .accept_proposal_json(r#"{"id":"p1"}"#, None)
        .unwrap_err();
    golden("stale_proposal", &stale);
    golden(
        "proposal_accept_forced",
        &session
            .accept_proposal_json(r#"{"id":"p1","force":true}"#, None)
            .unwrap(),
    );
    session
        .propose_json(
            r#"{"agentId":"agent","note":null,"edits":[{"sheet":0,"row":2,"col":0,"input":"x"}]}"#,
            None,
        )
        .unwrap();
    golden(
        "proposal_reject",
        &session.reject_proposal_json(r#"{"id":"p2"}"#).unwrap(),
    );
}

#[test]
fn edit_outcome_wire() {
    let mut session = session();
    let base = session.document_version();
    let request = format!(
        r#"{{"expectVersion":"{base}","steps":[{{"op":"setCellInputs","target":{{"sheetId":"sheet:0","range":{{"kind":"a1","a1":"B1"}}}},"inputs":[["7"]]}}]}}"#
    );
    let validation = session.validate_edits_json(&request).unwrap();
    golden("validation", &validation.replace(&base, "<base>"));
    let applied = session.apply_edits_json(&request).unwrap();
    let next = session.document_version();
    golden(
        "application",
        &applied.replace(&base, "<base>").replace(&next, "<next>"),
    );
    let stale = session.apply_edits_json(&request).unwrap();
    golden("stale_refusal", &stale.replace(&next, "<next>"));
}
