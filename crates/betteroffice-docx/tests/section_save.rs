use betteroffice_docx::{Document, EditRequest, get_paragraph_text};
use serde_json::json;

include!("../../docx-edit/tests/support/section_package.rs");

fn check_saved(document: &Document) {
    let reopen = |bytes: Vec<u8>, before: &str| {
        assert_section(&bytes, FIRST);
        let opened = Document::open(&bytes).unwrap();
        assert_eq!(get_paragraph_text(opened.paragraphs()[0]), before);
        assert_eq!(get_paragraph_text(opened.paragraphs()[1]), "Section end!");
        opened
    };
    let mut reopened = reopen(document.save().unwrap(), "Before");
    reopened
        .replace_paragraph_text("1A000001", "Before!")
        .unwrap();
    reopen(reopened.save().unwrap(), "Before!");
}

#[test]
fn inserting_text_keeps_the_section_and_its_history() {
    let mut document = Document::open(&package(TAB, |p| p)).unwrap();
    let request = json!({"expectVersion": document.version().as_str(), "steps": [{
        "op": "insertText", "at": "end", "text": "!",
        "target": {"kind": "paragraph", "story": "body", "paraId": "1A000002"}
    }]});
    let batch = EditRequest::from_json(&request.to_string())
        .unwrap()
        .unwrap();
    assert!(document.apply_edits(&batch).unwrap().unwrap().applied);
    check_saved(&document);
}

#[test]
fn replacing_text_keeps_the_section_and_its_history() {
    let mut document = Document::open(&package(TAB, |p| p)).unwrap();
    document
        .replace_paragraph_text("1A000002", "Section end!")
        .unwrap();
    check_saved(&document);
}

#[test]
fn replacing_text_inside_a_content_control_keeps_the_section() {
    let source = package(TAB, |p| {
        format!(
            r#"<w:sdt><w:sdtPr><w:id w:val="7"/></w:sdtPr><w:sdtContent>{p}</w:sdtContent></w:sdt>"#
        )
    });
    let mut document = Document::open(&source).unwrap();
    document
        .replace_paragraph_text("1A000002", "Section end!")
        .unwrap();
    check_saved(&document);
}
