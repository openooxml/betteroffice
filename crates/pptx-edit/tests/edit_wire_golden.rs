//! Pins the JSON of edit versions, refusals, validations, applications, outcomes and proposals.

use std::path::Path;

use pptx_edit::engine::{Document, Host};
use pptx_edit::{
    DocumentVersion, EditApplication, EditFailureCode, EditHistory, EditRefusal, EditSource,
    EditValidation, TargetEdge, outcome_json, oversized_request,
};
use serde_json::{Value, json};

const DECK: &[u8] = include_bytes!("../../../apps/demo/public/betteroffice-demo.pptx");

const HOST: Host = Host {
    entropy: || 0,
    timer_ms: || 0.0,
};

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

fn normalized(json: &str, versions: &[&str]) -> String {
    versions
        .iter()
        .enumerate()
        .fold(json.to_owned(), |json, (index, version)| {
            json.replace(version, &format!("<version {index}>"))
        })
}

/// `json` with its trailing deck snapshot replaced by the snapshot's length and FNV-1a hash.
fn elided(json: &str) -> String {
    let (head, snapshot) = json.split_at(json.find(r#","snapshot":"#).unwrap());
    let hash = snapshot
        .bytes()
        .fold(0xcbf2_9ce4_8422_2325_u64, |hash, byte| {
            (hash ^ u64::from(byte)).wrapping_mul(0x0100_0000_01b3)
        });
    format!(
        r#"{head},"snapshot":"{} bytes, fnv {hash:016x}"}}"#,
        snapshot.len()
    )
}

fn first_story(document: &Document) -> Value {
    let read: Value = serde_json::from_str(&document.read_content_json("{}").unwrap()).unwrap();
    read["stories"][0].clone()
}

fn point(story: &Value) -> Value {
    json!({
        "kind": "range", "slideId": story["slideId"], "shapeId": story["shapeId"],
        "storyId": story["storyId"], "start": 0, "end": 0,
    })
}

#[test]
fn version_source_history_edges_and_codes() {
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
        EditFailureCode::Unsupported,
        EditFailureCode::InvalidStep,
        EditFailureCode::LimitExceeded,
    ];
    golden("codes", &serde_json::to_string(&codes).unwrap());
    golden(
        "oversized_request",
        &serde_json::to_string(&oversized_request(version)).unwrap(),
    );
}

#[test]
fn refusals_validations_and_applications() {
    let document = Document::open_collaborative(DECK, 91.0, HOST).unwrap();
    let base = document.document_version();
    let story = first_story(&document);
    let insert = |text: &str| json!({"op": "insertText", "target": point(&story), "at": "start", "text": text});

    let overlapping = document
        .apply_edits_json(
            &json!({"expectVersion": base, "steps": [insert("A"), insert("B")]}).to_string(),
        )
        .unwrap();
    golden("overlapping_refusal", &normalized(&overlapping, &[&base]));
    let refusal: EditRefusal = serde_json::from_str(&overlapping).unwrap();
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

    let request =
        json!({"expectVersion": base, "source": "agent", "steps": [insert("Draft: ")]}).to_string();
    let validation = document.validate_edits_json(&request).unwrap();
    golden("validation", &normalized(&validation, &[&base]));
    let typed: EditValidation = serde_json::from_str(&validation).unwrap();
    golden(
        "validation_typed",
        &normalized(&serde_json::to_string(&typed).unwrap(), &[&base]),
    );

    let application = document.apply_edits_json(&request).unwrap();
    let next = document.document_version();
    golden("application", &normalized(&application, &[&base, &next]));
    let typed: EditApplication = serde_json::from_str(&application).unwrap();
    golden(
        "application_typed",
        &normalized(&serde_json::to_string(&typed).unwrap(), &[&base, &next]),
    );

    let stale = document.apply_edits_json(&request).unwrap();
    golden("stale_refusal", &normalized(&stale, &[&next]));
}

#[test]
fn proposal_wire() {
    let document = Document::open_collaborative(DECK, 92.0, HOST).unwrap();
    let story = first_story(&document);
    let proposal = json!({
        "agentId": "agent",
        "note": null,
        "edits": [{"type": "replaceText", "storyId": story["storyId"], "start": 0, "end": 0, "text": "Reviewed "}],
    })
    .to_string();
    golden("proposal", &document.propose_json(&proposal).unwrap());
    golden("proposal_list", &document.list_proposals_json().unwrap());
    golden(
        "proposal_preview",
        &elided(&document.preview_proposal_json(r#"{"id":"p1"}"#).unwrap()),
    );

    let version = document.document_version();
    let edit = json!({
        "expectVersion": version,
        "steps": [{"op": "insertText", "target": point(&story), "at": "start", "text": "Moved "}],
    })
    .to_string();
    assert!(
        document
            .apply_edits_json(&edit)
            .unwrap()
            .contains(r#""ok":true"#)
    );
    golden(
        "proposal_list_stale",
        &document.list_proposals_json().unwrap(),
    );
    let stale = document.accept_proposal_json(r#"{"id":"p1"}"#).unwrap_err();
    golden("stale_proposal", &stale.message);
    golden(
        "proposal_accept_forced",
        &elided(
            &document
                .accept_proposal_json(r#"{"id":"p1","force":true}"#)
                .unwrap(),
        ),
    );
    document.propose_json(&proposal).unwrap();
    golden(
        "proposal_reject",
        &document.reject_proposal_json(r#"{"id":"p2"}"#).unwrap(),
    );
}
