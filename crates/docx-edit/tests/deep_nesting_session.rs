use std::sync::Arc;

use docx_edit::session::{EditSessionCore, Host};
use serde_json::{Value, json};

#[allow(dead_code)]
mod source {
    include!(concat!(env!("CARGO_MANIFEST_DIR"), "/../docx-parse/tests/deep_nesting.rs"));
}

fn session() -> EditSessionCore {
    EditSessionCore::new(1, Host::new(Arc::new(|| 0), Arc::new(|| 1), Arc::new(|| 0.0)))
}

fn paragraph(session: &EditSessionCore, text: &str) -> Option<(String, String)> {
    session.story_ids().into_iter().find_map(|story| {
        let entries: Vec<Value> = serde_json::from_str(&session.paragraphs(&story).unwrap()).unwrap();
        let entry = entries.iter().find(|entry| entry["text"] == text)?;
        Some((story, entry["paraId"].as_str()?.to_owned()))
    })
}

fn open_edit_save(shape: &str, depth: usize) {
    let bytes = source::package(shape, depth);
    let session = session();
    session.open_docx(&bytes, true, None, None).unwrap();
    session.layout_document_with_regions_json(
        r#"{"options":{"pageSize":{"w":816,"h":1056},"margins":{"top":96,"bottom":96,"left":96,"right":96}}}"#,
    ).unwrap();
    for text in ["Top", "Hello"] {
        let (story, id) = paragraph(&session, text).unwrap();
        session.insert_text(&story, &id, 0, "Edited ", None, None).unwrap();
    }

    let plan: Value = serde_json::from_str(&session.paragraph_save_plan().unwrap()).unwrap();
    let mut splices = plan["splicedParts"].as_array().unwrap().clone();
    for part in &mut splices {
        part.as_object_mut().unwrap().remove("sectionOnly");
        part["paragraphs"] = json!(
            part["paragraphs"].as_array().unwrap().iter().map(|entry| &entry[0]).collect::<Vec<_>>()
        );
    }
    let request = json!({
        "determinism": {"seed": "0".repeat(64), "now": "2026-01-01T00:00:00.000Z"},
        "document": {"content": []},
        "options": {"updateModifiedDate": false},
        "paragraphIds": {
            "assignments": plan["assignments"],
            "patchedParts": plan["patchedParts"],
            "splicedParts": splices,
        },
    });
    let saved = docx_parse::write_docx_s13_json(&request.to_string(), &bytes).unwrap();
    let reopened = self::session();
    reopened.open_docx(&saved, true, None, None).unwrap();
    for text in ["Edited Top", "Edited Hello"] {
        assert!(paragraph(&reopened, text).is_some(), "{shape} at {depth}: missing {text}");
    }
}

#[test]
fn fixed_depth_open_layout_edit_save_and_reopen() {
    for shape in source::SHAPES {
        for depth in [26, 27, 31, 64] {
            open_edit_save(shape, depth);
        }
    }
}

#[test]
fn refusal_keeps_the_session_usable() {
    for shape in source::SHAPES {
        let session = session();
        let error = session.open_docx(&source::package(shape, 65), true, None, None).unwrap_err();
        assert_eq!(format!("{:?}", error.kind), "ResourceLimit { kind: \"nestingDepth\" }");
        session.open_docx(&source::package(shape, 1), true, None, None).unwrap();
        assert!(paragraph(&session, "Hello").is_some());
    }
}
