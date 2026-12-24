//! Pins the JSON of edit versions, refusals, validations, applications and outcomes.

use std::path::Path;

use betteroffice_xlsx::{
    Cell, CellRef, CellValue, DocumentVersion, EditApplication, EditFailureCode, EditHistory,
    EditRefusal, EditSource, EditValidation, Sheet, Workbook, WorkbookModel, outcome_json,
};
use serde_json::json;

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

fn workbook() -> Workbook {
    let mut sheet = Sheet::new("Data");
    sheet.set_cell(
        CellRef::parse_a1("A1").unwrap(),
        Cell {
            value: CellValue::Number { value: 1.0 },
            ..Cell::default()
        },
    );
    sheet.set_cell(
        CellRef::parse_a1("B1").unwrap(),
        Cell {
            value: CellValue::Number { value: 2.0 },
            formula: Some("A1*2".to_owned()),
            ..Cell::default()
        },
    );
    let mut model = WorkbookModel::default();
    model.sheets.push(sheet);
    let parts = xlsx_parse::serialize_workbook(&model).unwrap();
    Workbook::open(&ooxml_opc::rezip_parts(&parts).unwrap()).unwrap()
}

fn inputs(range: &str, inputs: serde_json::Value) -> serde_json::Value {
    json!({ "op": "setCellInputs", "target": { "sheetId": "sheet:0", "range": { "kind": "a1", "a1": range } }, "inputs": inputs })
}

fn normalized(json: &str, versions: &[&DocumentVersion]) -> String {
    versions
        .iter()
        .enumerate()
        .fold(json.to_owned(), |json, (index, version)| {
            json.replace(version.as_str(), &format!("<version {index}>"))
        })
}

#[test]
fn version_source_history_and_codes() {
    let version = DocumentVersion::from("0123abcd-7");
    assert_eq!(serde_json::to_string(&version).unwrap(), r#""0123abcd-7""#);
    assert_eq!(version.to_string(), "0123abcd-7");
    assert_eq!(version, DocumentVersion::from("0123abcd-7".to_owned()));
    assert_eq!(
        serde_json::from_str::<DocumentVersion>(r#""x-1""#).unwrap(),
        DocumentVersion::from("x-1")
    );
    let values = [
        serde_json::to_string(&EditSource::Host).unwrap(),
        serde_json::to_string(&EditSource::Agent).unwrap(),
        serde_json::to_string(&EditHistory::Separate).unwrap(),
        serde_json::to_string(&EditHistory::None).unwrap(),
        serde_json::to_string(&EditSource::default()).unwrap(),
        serde_json::to_string(&EditHistory::default()).unwrap(),
    ];
    golden("enums", &format!("[{}]", values.join(",")));
    let codes = [
        EditFailureCode::StaleVersion,
        EditFailureCode::MissingTarget,
        EditFailureCode::ContentMismatch,
        EditFailureCode::OverlappingSteps,
        EditFailureCode::LockedTarget,
        EditFailureCode::Unsupported,
        EditFailureCode::InvalidStep,
        EditFailureCode::LimitExceeded,
    ];
    golden("codes", &serde_json::to_string(&codes).unwrap());
    for code in codes {
        let json = serde_json::to_string(&code).unwrap();
        assert_eq!(
            serde_json::from_str::<EditFailureCode>(&json).unwrap(),
            code
        );
    }
}

#[test]
fn refusals_validations_and_applications() {
    let mut workbook = workbook();
    let base = workbook.version();

    let stale = workbook
        .apply_edits_json(
            &json!({ "expectVersion": "stale-0", "steps": [inputs("A1", json!([["3"]]))] })
                .to_string(),
        )
        .unwrap();
    golden("stale_refusal", &normalized(&stale, &[&base]));

    let overlapping = workbook
        .apply_edits_json(
            &json!({
                "expectVersion": base,
                "steps": [inputs("A1:A2", json!([["1"], ["2"]])), inputs("A2", json!([["3"]]))],
            })
            .to_string(),
        )
        .unwrap();
    golden("overlapping_refusal", &normalized(&overlapping, &[&base]));
    let refusal: EditRefusal = serde_json::from_str(&overlapping).unwrap();
    assert_eq!(refusal.failure.code, EditFailureCode::OverlappingSteps);
    golden(
        "overlapping_refusal_typed",
        &normalized(&serde_json::to_string(&refusal).unwrap(), &[&base]),
    );
    golden(
        "overlapping_outcome",
        &normalized(
            &outcome_json::<EditApplication>(&Err(refusal)).unwrap(),
            &[&base],
        ),
    );

    let request = json!({
        "expectVersion": base,
        "source": "agent",
        "steps": [inputs("A1", json!([["5"]]))],
    })
    .to_string();
    let validation = workbook.validate_edits_json(&request).unwrap();
    golden("validation", &normalized(&validation, &[&base]));
    let typed: EditValidation = serde_json::from_str(&validation).unwrap();
    golden(
        "validation_typed",
        &normalized(&serde_json::to_string(&typed).unwrap(), &[&base]),
    );
    golden(
        "validation_outcome",
        &normalized(&outcome_json(&Ok(typed)).unwrap(), &[&base]),
    );

    let application = workbook.apply_edits_json(&request).unwrap();
    let next = workbook.version();
    golden("application", &normalized(&application, &[&base, &next]));
    let typed: EditApplication = serde_json::from_str(&application).unwrap();
    golden(
        "application_typed",
        &normalized(&serde_json::to_string(&typed).unwrap(), &[&base, &next]),
    );
}
