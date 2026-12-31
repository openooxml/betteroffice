//! Pins the JSON of edit versions, refusals, validations, applications and outcomes.

use std::path::Path;
use std::sync::Arc;

use docx_edit::session::{EditSessionCore, Host};
use docx_edit::{
    DocumentVersion, EditApplication, EditFailureCode, EditFailureReason, EditHistory, EditRefusal,
    EditSource, EditValidation, TargetEdge,
};
use serde_json::{Value, json};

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

fn normalized(json: &str, ids: &[(&str, &str)]) -> String {
    ids.iter().fold(json.to_owned(), |json, (name, id)| {
        json.replace(id, &format!("<{name}>"))
    })
}

/// A session over one body paragraph, and that paragraph's id.
fn session() -> (EditSessionCore, String) {
    let session = EditSessionCore::new(
        7,
        Host::new(Arc::new(|| 0), Arc::new(|| 1), Arc::new(|| 0.0)),
    );
    let receipt: Value = serde_json::from_str(
        &session
            .load_json(r#"[{"storyId":"body","paragraphs":[{"text":"Alpha beta"}]}]"#)
            .unwrap(),
    )
    .unwrap();
    let para_id = receipt["body"][0].as_str().unwrap().to_owned();
    (session, para_id)
}

fn search(para_id: &str, text: &str) -> Value {
    json!({
        "kind": "search", "text": text, "view": "accepted",
        "within": {"kind": "paragraph", "story": "body", "paraId": para_id},
    })
}

#[test]
fn version_source_history_edges_codes_and_reasons() {
    let version = DocumentVersion::from("00000000000000ff-3");
    assert_eq!(
        serde_json::to_string(&version).unwrap(),
        r#""00000000000000ff-3""#
    );
    assert_eq!(version.to_string(), version.as_str());
    assert_eq!(
        version,
        DocumentVersion::from("00000000000000ff-3".to_owned())
    );
    let values = [
        serde_json::to_string(&EditSource::Host).unwrap(),
        serde_json::to_string(&EditSource::Agent).unwrap(),
        serde_json::to_string(&EditHistory::Separate).unwrap(),
        serde_json::to_string(&EditHistory::None).unwrap(),
        serde_json::to_string(&TargetEdge::Start).unwrap(),
        serde_json::to_string(&TargetEdge::End).unwrap(),
    ];
    golden("enums", &format!("[{}]", values.join(",")));
    let codes = [
        EditFailureCode::StaleVersion,
        EditFailureCode::MissingTarget,
        EditFailureCode::AmbiguousTarget,
        EditFailureCode::ContentMismatch,
        EditFailureCode::OverlappingSteps,
        EditFailureCode::LockedTarget,
        EditFailureCode::TrackedRevisionConflict,
        EditFailureCode::Unsupported,
        EditFailureCode::InvalidStep,
        EditFailureCode::LimitExceeded,
    ];
    golden("codes", &serde_json::to_string(&codes).unwrap());
    golden(
        "reasons",
        &serde_json::to_string(&[
            EditFailureReason::InvalidText,
            EditFailureReason::CellHasNoStory,
        ])
        .unwrap(),
    );
}

#[test]
fn refusals_validations_and_applications() {
    let (session, para_id) = session();
    let base = session.version();
    let ids = [("base", base.as_str()), ("para", para_id.as_str())];

    let overlapping = session
        .apply_edits_json(
            &json!({
                "expectVersion": base,
                "steps": [
                    {"op": "replaceText", "target": search(&para_id, "beta"), "text": "B"},
                    {"op": "deleteText", "target": search(&para_id, "beta")},
                ],
            })
            .to_string(),
        )
        .unwrap();
    golden("overlapping_refusal", &normalized(&overlapping, &ids));
    let refusal: EditRefusal = serde_json::from_str(&overlapping).unwrap();
    golden(
        "overlapping_refusal_typed",
        &normalized(&serde_json::to_string(&refusal).unwrap(), &ids),
    );

    let surrogate = session
        .apply_edits_json(&format!(
            r#"{{"expectVersion":"{base}","steps":[{{"op":"replaceText","target":{},"text":"x"}},{{"op":"setContentControlText","target":{{"kind":"tag","tag":"name"}},"text":"\ud800"}}]}}"#,
            search(&para_id, "Alpha")
        ))
        .unwrap();
    golden("reason_refusal", &normalized(&surrogate, &ids));
    let refusal: EditRefusal = serde_json::from_str(&surrogate).unwrap();
    golden(
        "reason_refusal_typed",
        &normalized(&serde_json::to_string(&refusal).unwrap(), &ids),
    );

    let request = json!({
        "expectVersion": base,
        "source": "agent",
        "steps": [{"op": "insertText", "target": search(&para_id, "beta"), "at": "end", "text": "!"}],
    })
    .to_string();
    let validation = session.validate_edits_json(&request).unwrap();
    golden("validation", &normalized(&validation, &ids));
    let typed: EditValidation = serde_json::from_str(&validation).unwrap();
    golden(
        "validation_typed",
        &normalized(&serde_json::to_string(&typed).unwrap(), &ids),
    );

    let application = session.apply_edits_json(&request).unwrap();
    let next = session.version();
    let ids = [
        ("base", base.as_str()),
        ("para", para_id.as_str()),
        ("next", next.as_str()),
    ];
    golden("application", &normalized(&application, &ids));
    let typed: EditApplication = serde_json::from_str(&application).unwrap();
    golden(
        "application_typed",
        &normalized(&serde_json::to_string(&typed).unwrap(), &ids),
    );

    let stale = session.apply_edits_json(&request).unwrap();
    golden("stale_refusal", &normalized(&stale, &ids));
}
