use docx_edit::{DryRunOptions, EditRequest, EditingDoc, UndoSession, seed_from_docx};
use serde_json::json;

fn seeded() -> EditingDoc {
    let doc = EditingDoc::new(7);
    seed_from_docx(
        &doc,
        &std::fs::read(concat!(
            env!("CARGO_MANIFEST_DIR"),
            "/../../packages/docx/src/yrs/__fixtures__/content-controls/template.docx"
        ))
        .unwrap(),
    )
    .unwrap();
    doc
}

fn fill(doc: &EditingDoc, text: &str) -> EditRequest {
    serde_json::from_value(json!({
        "expectVersion": doc.version().as_str(),
        "steps": [{
            "op": "setContentControlText",
            "target": { "kind": "id", "controlId": "body|10000003|0" },
            "text": text,
        }],
    }))
    .unwrap()
}

#[test]
fn filling_a_control_lists_its_before_and_after_text() {
    let doc = seeded();
    let undo = UndoSession::new();
    let first = fill(&doc, "REF-1");
    let dry = doc
        .dry_run(&first, &DryRunOptions::default())
        .unwrap()
        .unwrap();
    assert!(dry.would_apply);
    assert_eq!(dry.steps.len(), 1);
    assert_eq!(dry.steps[0].matches, 1);
    assert_eq!(dry.steps[0].changes.len(), 1);
    assert_eq!(dry.steps[0].changes[0].after, "REF-1");
    assert!(doc.apply_edits(&first, &undo).unwrap().unwrap().applied);

    let second = fill(&doc, "REF-2");
    let dry = doc
        .dry_run(&second, &DryRunOptions::default())
        .unwrap()
        .unwrap();
    assert_eq!(dry.steps[0].changes[0].before, "REF-1");
    assert_eq!(dry.steps[0].changes[0].after, "REF-2");

    assert!(doc.apply_edits(&second, &undo).unwrap().unwrap().applied);
    let same = fill(&doc, "REF-2");
    let dry = doc
        .dry_run(&same, &DryRunOptions::default())
        .unwrap()
        .unwrap();
    assert!(dry.steps[0].changes.is_empty());
}
