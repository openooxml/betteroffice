use betteroffice_docx::{CheckpointError, Document, EditRequest, Error};
use serde_json::json;

const NS: &str = concat!(
    r#"xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main" "#,
    r#"xmlns:w14="http://schemas.microsoft.com/office/word/2010/wordml""#
);

fn package() -> Vec<u8> {
    let body = [
        r#"<w:p w14:paraId="1A000001"><w:r><w:t>Alpha</w:t></w:r></w:p>"#,
        r#"<w:p w14:paraId="1A000002"><w:r><w:t>Bravo</w:t></w:r></w:p>"#,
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
                r#"<w:document {NS}><w:body>{body}<w:sectPr><w:pgSz w:w="12240" w:h="15840"/></w:sectPr></w:body></w:document>"#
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

fn append(document: &mut Document, text: &str) {
    let request = json!({
        "expectVersion": document.version().as_str(),
        "steps": [{
            "op": "insertText",
            "target": { "kind": "paragraph", "story": "body", "paraId": "1A000001" },
            "at": "end",
            "text": text,
        }],
    });
    let request = EditRequest::from_json(&request.to_string())
        .unwrap()
        .unwrap();
    assert!(document.apply_edits(&request).unwrap().unwrap().applied);
}

fn three_batches(document: &mut Document) {
    for text in [" one", " two", " three"] {
        append(document, text);
    }
}

#[test]
fn restore_returns_to_the_checkpoint_and_its_redo_returns_to_the_edits() {
    let mut document = Document::open(&package()).unwrap();
    append(&mut document, " before");
    let saved = document.save().unwrap();
    let checkpoint = document.checkpoint("before").unwrap();
    three_batches(&mut document);
    let edited = document.save().unwrap();
    assert_ne!(saved, edited);

    let outcome = document.restore(&checkpoint).unwrap();
    assert_eq!(outcome.steps, 1);
    assert!(!outcome.overlapped);
    assert_eq!(outcome.version, document.version());
    assert_eq!(document.save().unwrap(), saved);

    let redo = outcome.redo.unwrap();
    document.restore(&redo).unwrap();
    assert_eq!(document.save().unwrap(), edited);

    document.restore(&checkpoint).unwrap();
    assert_eq!(document.save().unwrap(), saved);
}

#[test]
fn a_restored_document_keeps_editing() {
    let mut document = Document::open(&package()).unwrap();
    let saved = document.save().unwrap();
    let checkpoint = document.checkpoint("clean").unwrap();
    three_batches(&mut document);
    document.restore(&checkpoint).unwrap();
    assert_eq!(document.save().unwrap(), saved);
    append(&mut document, " after");
    assert_ne!(document.save().unwrap(), saved);
}

#[test]
fn a_discarded_checkpoint_cannot_be_restored() {
    let mut document = Document::open(&package()).unwrap();
    let checkpoint = document.checkpoint("gone").unwrap();
    document.discard(&checkpoint);
    assert!(matches!(
        document.restore(&checkpoint),
        Err(Error::Checkpoint(CheckpointError::Unknown { .. }))
    ));
}

#[test]
fn a_collaborative_document_refuses_checkpoints() {
    let mut document = Document::open_collaborative(&package(), 101).unwrap();
    assert!(matches!(
        document.checkpoint("shared"),
        Err(Error::Checkpoint(CheckpointError::Unsupported { .. }))
    ));
}

#[test]
fn restore_covers_direct_paragraph_edits() {
    let mut document = Document::open(&package()).unwrap();
    let saved = document.save().unwrap();
    let checkpoint = document.checkpoint("clean").unwrap();
    document
        .replace_paragraph_text("1A000002", "Bravo direct")
        .unwrap();
    append(&mut document, " session");
    document.restore(&checkpoint).unwrap();
    assert_eq!(document.save().unwrap(), saved);
}
