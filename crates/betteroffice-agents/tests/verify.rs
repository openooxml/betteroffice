use betteroffice_agents::{
    DocxAgentDocument, VerifyOptions, VerifyReport, open_docx, open_pptx, open_xlsx,
};
use betteroffice_docx::EditRequest;
use betteroffice_pptx::EditCtx;
use betteroffice_xlsx::{CellRef, Sheet, SheetId, Workbook, WorkbookModel};
use serde_json::{Value, json};

const DECK: &[u8] = include_bytes!("../../../apps/demo/public/betteroffice-demo.pptx");
const MAIN: &str = "word/document.xml";

fn docx() -> Vec<u8> {
    let parts = [
        (
            "[Content_Types].xml",
            concat!(
                r#"<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">"#,
                r#"<Default Extension="rels" "#,
                r#"ContentType="application/vnd.openxmlformats-package.relationships+xml"/>"#,
                r#"<Override PartName="/word/document.xml" "#,
                r#"ContentType="application/vnd.openxmlformats-officedocument."#,
                r#"wordprocessingml.document.main+xml"/></Types>"#,
            ),
        ),
        (
            "_rels/.rels",
            concat!(
                r#"<Relationships "#,
                r#"xmlns="http://schemas.openxmlformats.org/package/2006/relationships">"#,
                r#"<Relationship Id="rId1" Target="word/document.xml" "#,
                r#"Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/"#,
                r#"officeDocument"/></Relationships>"#,
            ),
        ),
        (
            MAIN,
            concat!(
                r#"<w:document "#,
                r#"xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main" "#,
                r#"xmlns:w14="http://schemas.microsoft.com/office/word/2010/wordml"><w:body>"#,
                r#"<w:p w14:paraId="1A000000"><w:r><w:t>First line</w:t></w:r></w:p>"#,
                r#"<w:p w14:paraId="1A000001"><w:bookmarkStart w:id="7" w:name="mark"/>"#,
                r#"<w:r><w:t>Second line</w:t></w:r><w:bookmarkEnd w:id="7"/></w:p>"#,
                "<w:sectPr/></w:body></w:document>",
            ),
        ),
    ];
    let parts = parts.map(|(path, xml)| (path.to_owned(), xml.as_bytes().to_vec()));
    ooxml_opc::rezip_parts(&parts).unwrap()
}

fn append() -> Value {
    let target = json!({ "kind": "paragraph", "story": "body", "paraId": "1A000000" });
    json!({ "op": "insertText", "target": target, "at": "end", "text": " more" })
}

fn write(document: &mut DocxAgentDocument, step: Value) {
    let version = document.document().version();
    let request = json!({ "expectVersion": version.as_str(), "source": "agent", "steps": [step] });
    let request = EditRequest::from_json(&request.to_string())
        .unwrap()
        .unwrap();
    document
        .document_mut()
        .apply_edits(&request)
        .unwrap()
        .unwrap();
}

fn only_changed(report: &VerifyReport, part: &str) {
    assert_eq!(report.parts.changed, [part]);
    assert!(report.parts.added.is_empty());
    assert!(report.parts.removed.is_empty());
    assert!(report.lost.is_empty(), "{:?}", report.lost);
    assert_eq!(report.unchecked.len(), 3);
}

#[test]
fn an_unedited_document_keeps_every_part() {
    let source = docx();
    let document = open_docx(&source).unwrap();
    let report = document.verify_against(&source, None).unwrap();
    assert_eq!(report.parts.identical, 3);
    assert!(report.parts.changed.is_empty());
    assert!(report.parts.added.is_empty());
    assert!(report.parts.removed.is_empty());
    assert!(report.lost.is_empty());
}

#[test]
fn a_document_is_compared_with_the_file_it_was_opened_from() {
    let source = docx();
    let mut document = open_docx(&source).unwrap();
    let request = json!({ "author": "Agent", "edits": [append()] });
    let proposal = document
        .propose(serde_json::from_value(request).unwrap())
        .unwrap();
    let now = document.verify(None, &Default::default()).unwrap();
    assert_eq!(now.parts.unwrap().changed, [""; 0]);
    let then = document
        .verify(Some(&proposal.id), &Default::default())
        .unwrap();
    let exported = document.export(Some(&proposal.id)).unwrap();
    assert_eq!(
        serde_json::to_value(then).unwrap(),
        json!({
            "reopened": true, "bytes": exported.len(), "paragraphs": 2,
            "checks": ["save", "reopen", "structure"],
            "unchecked": ["visual fidelity", "semantic correctness"],
            "parts": { "identical": 2, "changed": [MAIN], "added": [], "removed": [] },
            "lost": []
        })
    );
    let options = VerifyOptions {
        structure: Some(false),
    };
    let report = document.verify(None, &options).unwrap();
    assert_eq!(report.checks, ["save", "reopen"]);
    assert_eq!(
        report.unchecked,
        ["visual fidelity", "semantic correctness", "structure"]
    );
    assert_eq!((report.parts, report.lost), (None, None));
}

#[test]
fn a_part_that_cannot_be_compared_is_named() {
    let name = "word/document.part";
    let parts = ooxml_opc::unzip_parts(&docx()).unwrap().into_iter();
    let parts = parts.map(|(path, bytes)| {
        let text = String::from_utf8(bytes).unwrap();
        (
            path.replace(MAIN, name),
            text.replace(MAIN, name).into_bytes(),
        )
    });
    let source = ooxml_opc::rezip_parts(&parts.collect::<Vec<_>>()).unwrap();
    let mut document = open_docx(&source).unwrap();
    write(&mut document, append());
    let report = document.verify(None, &Default::default()).unwrap();
    assert_eq!(report.parts.unwrap().changed, [name]);
    assert_eq!(
        report.unchecked,
        [
            "visual fidelity",
            "semantic correctness",
            "the content of word/document.part"
        ]
    );
}

#[test]
fn an_edited_document_still_has_the_file_it_was_opened_from() {
    let source = docx();
    let mut document = open_docx(&source).unwrap();
    write(&mut document, append());
    assert_eq!(document.document().source_bytes(), source);
    assert_ne!(document.export(None).unwrap(), source);
}

#[test]
fn an_unreadable_source_is_an_invalid_argument() {
    let document = open_docx(&docx()).unwrap();
    let error = document.verify_against(b"not a zip", None).unwrap_err();
    assert_eq!(error.code, "INVALID_ARGUMENT");
    assert!(error.message.contains("not an Office file"));
}

#[test]
fn typing_changes_only_the_document_part() {
    let source = docx();
    let mut document = open_docx(&source).unwrap();
    write(&mut document, append());
    let report = document.verify_against(&source, None).unwrap();
    assert_eq!(report.parts.identical, 2);
    only_changed(&report, MAIN);
}

#[test]
fn the_wire_report_includes_the_deleted_paragraph_and_its_bookmark() {
    let source = docx();
    let mut document = open_docx(&source).unwrap();
    let delete = json!({
        "op": "deleteParagraphs", "story": "body",
        "firstParaId": "1A000001", "lastParaId": "1A000001",
    });
    write(&mut document, delete);
    let report = document.verify_against(&source, None).unwrap();
    let wire = json!({
        "reopened": true,
        "bytes": document.export(None).unwrap().len(),
        "checks": ["save", "reopen", "structure"],
        "unchecked": ["visual fidelity", "semantic correctness", "text and attribute values"],
        "parts": { "identical": 2, "changed": [MAIN], "added": [], "removed": [] },
        "lost": [
            { "part": MAIN, "name": "w:bookmarkEnd", "source": 1, "saved": 0 },
            { "part": MAIN, "name": "w:bookmarkStart", "source": 1, "saved": 0 },
            { "part": MAIN, "name": "w:p", "source": 2, "saved": 1 },
            { "part": MAIN, "name": "w:r", "source": 2, "saved": 1 },
            { "part": MAIN, "name": "w:t", "source": 2, "saved": 1 },
        ],
    });
    assert_eq!(serde_json::to_value(&report).unwrap(), wire);
    let decoded: VerifyReport = serde_json::from_value(wire).unwrap();
    assert_eq!(decoded, report);
    let own = document.verify(None, &Default::default()).unwrap();
    assert_eq!(
        (own.parts, own.lost),
        (Some(report.parts), Some(report.lost))
    );
}

#[test]
fn verifying_a_proposal_leaves_it_pending_and_the_document_unchanged() {
    let source = docx();
    let mut document = open_docx(&source).unwrap();
    let request = json!({ "author": "Agent", "edits": [append()] });
    let proposal = document
        .propose(serde_json::from_value(request).unwrap())
        .unwrap();
    let version = document.document().version();
    let pending = document.list_proposals().unwrap();
    let saved = document.export(None).unwrap();

    let preview = document
        .verify_against(&source, Some(&proposal.id))
        .unwrap();
    only_changed(&preview, MAIN);
    let current = document.verify_against(&source, None).unwrap();
    assert_eq!(current.parts.identical, 3);
    assert!(current.parts.changed.is_empty());
    assert_eq!(document.document().version(), version);
    assert_eq!(document.export(None).unwrap(), saved);
    assert_eq!(document.list_proposals().unwrap(), pending);
}

#[test]
fn moving_a_shape_changes_only_its_slide() {
    let deck = open_pptx(DECK).unwrap();
    let presentation = deck.presentation();
    let snapshot = presentation.snapshot().unwrap();
    let slide = &snapshot.slides[0];
    let shape = &slide.shapes[0];
    presentation
        .move_shape(&EditCtx::local("Editor"), &slide.id, &shape.id, 111, 222)
        .unwrap();
    let report = deck.verify_against(DECK, None).unwrap();
    only_changed(&report, "ppt/slides/slide1.xml");
}

#[test]
fn entering_a_number_changes_only_its_worksheet() {
    let model = WorkbookModel {
        sheets: vec![Sheet::new("Data")],
        ..Default::default()
    };
    let source = Workbook::from_model(model).unwrap().save().unwrap();
    let mut book = open_xlsx(&source).unwrap();
    let cell = CellRef::parse_a1("A1").unwrap();
    book.workbook_mut()
        .edit_cell(SheetId(0), cell, "3", Default::default())
        .unwrap();
    let report = book.verify_against(&source, None).unwrap();
    only_changed(&report, "xl/worksheets/sheet1.xml");
}
