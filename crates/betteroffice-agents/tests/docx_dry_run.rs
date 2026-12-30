use betteroffice_agents::docx::{ProposalChange, ProposalChangeKind as Kind};
use betteroffice_agents::{DocxAgentDocument, open_docx};
use betteroffice_docx::{EditApplication, EditRequest, EditStep, get_paragraph_text};
use serde_json::{Value, json};

const W: &str = "http://schemas.openxmlformats.org/wordprocessingml/2006/main";
const W14: &str = "http://schemas.microsoft.com/office/word/2010/wordml";
const REL: &str = "http://schemas.openxmlformats.org/package/2006/relationships";

fn open() -> DocxAgentDocument {
    let paragraph = |index: usize, text: &str| {
        format!(r#"<w:p w14:paraId="1A00000{index}"><w:r><w:t>{text}</w:t></w:r></w:p>"#)
    };
    let lines = ["First line", "Second line", "Third line", "Fourth line"];
    let body: String = lines
        .iter()
        .enumerate()
        .map(|(index, text)| paragraph(index, text))
        .collect();
    let parts = [
        (
            "[Content_Types].xml",
            r#"<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Override PartName="/word/document.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"/></Types>"#.to_owned(),
        ),
        (
            "_rels/.rels",
            format!(r#"<Relationships xmlns="{REL}"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="word/document.xml"/></Relationships>"#),
        ),
        (
            "word/document.xml",
            format!(r#"<w:document xmlns:w="{W}" xmlns:w14="{W14}"><w:body>{body}<w:sectPr/></w:body></w:document>"#),
        ),
    ];
    let parts: Vec<_> = parts
        .into_iter()
        .map(|(path, xml)| (path.to_owned(), xml.into_bytes()))
        .collect();
    open_docx(&ooxml_opc::rezip_parts(&parts).unwrap()).unwrap()
}

fn target(index: usize) -> Value {
    json!({ "kind": "paragraph", "story": "body", "paraId": format!("1A00000{index}") })
}

fn steps(steps: &Value) -> Vec<EditStep> {
    serde_json::from_value(steps.clone()).unwrap()
}

fn apply(document: &mut DocxAgentDocument, steps: &Value) -> EditApplication {
    let version = document.document().version();
    let request = json!({ "expectVersion": version.as_str(), "source": "agent", "steps": steps });
    let request = EditRequest::from_json(&request.to_string())
        .unwrap()
        .unwrap();
    document
        .document_mut()
        .apply_edits(&request)
        .unwrap()
        .unwrap()
}

fn seen(change: &ProposalChange) -> (&str, Kind, &str, &str) {
    (
        &change.reference,
        change.kind,
        &change.old_text,
        &change.new_text,
    )
}

#[test]
fn it_tells_what_applying_then_does_and_leaves_the_document() {
    let mut document = open();
    let file = document.export(None).unwrap();
    let version = document.document().version();
    let batch = json!([
        { "op": "insertText", "target": target(0), "at": "end", "text": " typed" },
        { "op": "insertParagraphs", "target": { "story": "body", "paraId": "1A000001" }, "at": "end", "paragraphs": [{ "text": "New" }] },
        { "op": "deleteParagraphs", "story": "body", "firstParaId": "1A000003", "lastParaId": "1A000003" },
    ]);
    let dry = document.dry_run(steps(&batch)).unwrap();
    assert!(dry.would_apply);
    assert_eq!(dry.base_version, version.to_string());
    let changes: Vec<_> = dry.changes.iter().map(seen).collect();
    let new = dry.receipts[1].new_paragraphs[0].para_id.as_str();
    assert_eq!(
        changes,
        [
            ("1A000000", Kind::Changed, "", " typed"),
            (new, Kind::Inserted, "", "New"),
            ("1A000003", Kind::Deleted, "Fourth line", ""),
        ]
    );
    assert_eq!(document.document().version(), version);
    assert_eq!(document.export(None).unwrap(), file);

    let applied = apply(&mut document, &batch);
    assert_eq!(applied.receipts, dry.receipts);
    let paragraphs = document.document().paragraphs();
    let texts: Vec<_> = paragraphs.into_iter().map(get_paragraph_text).collect();
    let expected = ["First line typed", "Second line", "New", "Third line"];
    assert_eq!(texts, expected);
}

#[test]
fn restore_keeps_checkpoint_bytes_and_never_reissues_paragraph_ids() {
    let mut document = open();
    let insert = |text: &str| {
        json!([{ "op": "insertParagraphs", "target": { "story": "body", "paraId": "1A000001" },
            "at": "end", "paragraphs": [{ "text": text }] }])
    };
    apply(&mut document, &insert("Kept"));
    let start = document.checkpoint().unwrap();
    let file = document.export(None).unwrap();
    let x = apply(&mut document, &insert("X"));
    let old = &x.receipts[0].new_paragraphs[0].para_id;
    document.restore(&start.id).unwrap();
    assert_eq!(document.export(None).unwrap(), file);
    let paragraphs = document.document().paragraphs();
    assert_eq!(paragraphs.len(), 5);
    assert_eq!(get_paragraph_text(paragraphs[2]), "Kept");
    let dry = document.dry_run(steps(&insert("Y"))).unwrap();
    let y = apply(&mut document, &insert("Y"));
    assert_eq!(dry.receipts, y.receipts);
    assert_ne!(old, &y.receipts[0].new_paragraphs[0].para_id);
    let missing = document.read(old, &Default::default()).unwrap_err();
    assert_eq!(missing.code, "UNKNOWN_REF");
}

#[test]
fn an_edit_that_changes_nothing_says_so() {
    let document = open();
    let same = json!([{ "op": "replaceText", "target": target(0), "text": "First line" }]);
    let dry = document.dry_run(steps(&same)).unwrap();
    assert!(!dry.would_apply);
    assert!(dry.changes.is_empty());
    assert!(!dry.receipts[0].changed);
}

#[test]
fn a_format_change_is_listed_without_text() {
    let document = open();
    let bold = json!([{ "op": "formatText", "target": target(1), "set": { "bold": true } }]);
    let dry = document.dry_run(steps(&bold)).unwrap();
    let changes: Vec<_> = dry.changes.iter().map(seen).collect();
    assert_eq!(changes, [("1A000001", Kind::Formatted, "", "")]);
}

#[test]
fn it_refuses_what_applying_refuses() {
    let mut document = open();
    let missing = json!([{ "op": "replaceText", "target": {
        "kind": "paragraph", "story": "body", "paraId": "7FFFFFFF" }, "text": "x" }]);
    let refused = document.dry_run(steps(&missing)).unwrap_err();
    assert_eq!(refused.code, "missing-target");
    let request = json!({ "author": "Agent", "edits": missing });
    let proposed = document.propose(serde_json::from_value(request).unwrap());
    assert_eq!(proposed.unwrap_err(), refused);
}
