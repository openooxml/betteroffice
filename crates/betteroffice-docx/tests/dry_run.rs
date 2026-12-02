use betteroffice_docx::{Document, DryRunOptions, EditFailureCode, EditRequest};
use serde_json::{Value, json};

const NS: &str = concat!(
    r#"xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main" "#,
    r#"xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships" "#,
    r#"xmlns:w14="http://schemas.microsoft.com/office/word/2010/wordml" "#,
    r#"xmlns:w15="http://schemas.microsoft.com/office/word/2012/wordml" "#,
    r#"xmlns:mc="http://schemas.openxmlformats.org/markup-compatibility/2006" mc:Ignorable="w14 w15""#
);

fn package() -> Vec<u8> {
    let body = [
        r#"<w:p w14:paraId="1A000001" w14:textId="2B000001"><w:r><w:rPr><w:b/></w:rPr><w:t>Alpha bold</w:t></w:r></w:p>"#,
        r#"<w:p w14:paraId="1A000005" w14:textId="2B000005"><w:r><w:t>Epsilon plain</w:t></w:r></w:p>"#,
        r#"<w:p w14:paraId="1A000009" w14:textId="2B000009"><w:r><w:t>Zeta tail</w:t></w:r></w:p>"#,
    ]
    .concat();
    let parts = [
        (
            "[Content_Types].xml",
            r#"<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/><Override PartName="/word/document.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"/></Types>"#.to_owned(),
        ),
        (
            "_rels/.rels",
            r#"<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="word/document.xml"/></Relationships>"#.to_owned(),
        ),
        (
            "word/document.xml",
            format!(
                r#"<?xml version="1.0" encoding="UTF-8" standalone="yes"?><w:document {NS}><w:body>{body}<w:sectPr><w:pgSz w:w="12240" w:h="15840"/></w:sectPr></w:body></w:document>"#
            ),
        ),
    ];
    ooxml_opc::rezip_parts(
        &parts
            .into_iter()
            .map(|(path, xml)| (path.to_owned(), xml.into_bytes()))
            .collect::<Vec<_>>(),
    )
    .unwrap()
}

fn request(document: &Document, steps: Value) -> EditRequest {
    let request = json!({ "expectVersion": document.version().as_str(), "steps": steps });
    EditRequest::from_json(&request.to_string())
        .unwrap()
        .unwrap()
}

fn paragraph(para_id: &str) -> Value {
    json!({ "kind": "paragraph", "story": "body", "paraId": para_id })
}

fn insert_text(para_id: &str, text: &str) -> Value {
    json!({ "op": "insertText", "target": paragraph(para_id), "at": "end", "text": text })
}

fn replace_text(para_id: &str, text: &str) -> Value {
    json!({ "op": "replaceText", "target": paragraph(para_id), "text": text })
}

fn with_report() -> DryRunOptions {
    DryRunOptions {
        save_report: true,
        ..DryRunOptions::default()
    }
}

#[test]
fn a_dry_run_predicts_the_text_and_the_save_apply_makes() {
    let mut document = Document::open(&package()).unwrap();
    let batch = request(
        &document,
        json!([
            insert_text("1A000005", " typed"),
            replace_text("1A000001", "Alpha replaced"),
        ]),
    );
    let dry = document.dry_run(&batch, &with_report()).unwrap().unwrap();
    assert!(dry.would_apply);
    assert_eq!(dry.base_version, document.version());
    assert_eq!(dry.steps.len(), 2);
    assert_eq!(dry.steps[0].matches, 1);
    assert_eq!(dry.steps[0].changes[0].before, "");
    assert_eq!(dry.steps[0].changes[0].after, " typed");
    assert_eq!(dry.steps[1].changes[0].before, "Alpha bold");
    assert_eq!(dry.steps[1].changes[0].after, "Alpha replaced");
    assert!(!dry.steps[1].truncated);
    assert_eq!(dry.affected, ["body"]);
    assert!(dry.calculation.is_none());
    let predicted = dry.save_report.unwrap();

    assert!(document.apply_edits(&batch).unwrap().unwrap().applied);
    let saved = document.save_report().unwrap();
    assert_eq!(predicted.bytes, saved.bytes);
    assert_eq!(predicted.whole_model_write, saved.whole_model_write);
    assert_eq!(
        predicted.kept_unchanged.map(|kept| kept.structure),
        saved.kept_unchanged.map(|kept| kept.structure)
    );
    assert_eq!(
        predicted.structure_dropped.map(|dropped| dropped.len()),
        saved.structure_dropped.map(|dropped| dropped.len())
    );
}

#[test]
fn a_dry_run_changes_neither_the_document_nor_a_collaborator_view() {
    let source = package();
    let mut document = Document::open_collaborative(&source, 7).unwrap();
    let peer = Document::open_collaborative(&source, 8).unwrap();
    let version = document.version();
    let state = document.encode_state_as_update_v1().unwrap();
    let missing = peer.encode_state_vector_v1().unwrap();
    let outgoing = document.encode_diff_v1(&missing).unwrap();
    let saved = document.save().unwrap();

    let batch = request(&document, json!([insert_text("1A000005", " typed")]));
    let dry = document.dry_run(&batch, &with_report()).unwrap().unwrap();
    assert!(dry.would_apply);

    assert_eq!(document.version(), version);
    assert_eq!(document.encode_state_as_update_v1().unwrap(), state);
    assert_eq!(document.encode_diff_v1(&missing).unwrap(), outgoing);
    assert_eq!(document.save().unwrap(), saved);
    assert!(document.apply_edits(&batch).unwrap().unwrap().applied);
}

#[test]
fn a_dry_run_refuses_what_apply_refuses() {
    let document = Document::open(&package()).unwrap();
    let stale = request(&document, json!([insert_text("1A000005", " typed")]));
    let missing = request(&document, json!([insert_text("0F0F0F0F", " typed")]));
    let refusal = document
        .dry_run(&missing, &DryRunOptions::default())
        .unwrap()
        .unwrap_err();
    assert_eq!(refusal.failure.code, EditFailureCode::MissingTarget);
    let mut other = Document::open(&package()).unwrap();
    other.model_mut();
    let refusal = other
        .dry_run(&stale, &DryRunOptions::default())
        .unwrap()
        .unwrap_err();
    assert_eq!(refusal.failure.code, EditFailureCode::StaleVersion);
}

#[test]
fn a_batch_that_changes_nothing_would_not_apply() {
    let document = Document::open(&package()).unwrap();
    let batch = request(
        &document,
        json!([replace_text("1A000005", "Epsilon plain")]),
    );
    let dry = document.dry_run(&batch, &with_report()).unwrap().unwrap();
    assert!(!dry.would_apply);
    assert_eq!(dry.steps[0].matches, 0);
    assert!(dry.steps[0].changes.is_empty());
    assert!(dry.affected.is_empty());
    assert_eq!(dry.save_report.unwrap().bytes, document.save().unwrap());
}

fn delete_first_two() -> Value {
    json!({
        "op": "deleteParagraphs",
        "story": "body",
        "firstParaId": "1A000001",
        "lastParaId": "1A000005",
    })
}

#[test]
fn deleting_paragraphs_lists_each_removed_text() {
    let document = Document::open(&package()).unwrap();
    let batch = request(&document, json!([delete_first_two()]));
    let dry = document
        .dry_run(&batch, &DryRunOptions::default())
        .unwrap()
        .unwrap();
    assert!(dry.would_apply);
    let step = &dry.steps[0];
    assert_eq!(step.matches, 2);
    let changes: Vec<_> = step
        .changes
        .iter()
        .map(|change| (change.before.as_str(), change.after.as_str()))
        .collect();
    assert_eq!(changes, [("Alpha bold", ""), ("Epsilon plain", "")]);
    assert!(!step.truncated);
}

#[test]
fn inserting_paragraphs_lists_each_new_text() {
    let document = Document::open(&package()).unwrap();
    let batch = request(
        &document,
        json!([{
            "op": "insertParagraphs",
            "target": { "story": "body", "paraId": "1A000005" },
            "at": "end",
            "paragraphs": [{ "text": "One" }, { "text": "Two" }],
        }]),
    );
    let dry = document
        .dry_run(&batch, &DryRunOptions::default())
        .unwrap()
        .unwrap();
    let step = &dry.steps[0];
    assert_eq!(step.matches, 2);
    let changes: Vec<_> = step
        .changes
        .iter()
        .map(|change| (change.before.as_str(), change.after.as_str()))
        .collect();
    assert_eq!(changes, [("", "One"), ("", "Two")]);
}

#[test]
fn paragraph_changes_respect_max_changes() {
    let document = Document::open(&package()).unwrap();
    let batch = request(&document, json!([delete_first_two()]));
    let options = DryRunOptions {
        max_changes: 1,
        ..DryRunOptions::default()
    };
    let dry = document.dry_run(&batch, &options).unwrap().unwrap();
    let step = &dry.steps[0];
    assert_eq!(step.matches, 2);
    assert_eq!(step.changes.len(), 1);
    assert!(step.truncated);
}
