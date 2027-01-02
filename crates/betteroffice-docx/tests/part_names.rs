mod common;

use betteroffice_docx::{
    CompareOptions, CompareResult, Document, ExportOptions, RevisionView, StorySelection,
    compare_docx,
};
use common::parts_of;

const TYPE: &str = "application/vnd.openxmlformats-officedocument.wordprocessingml";
const LINK: &str = "http://schemas.openxmlformats.org/officeDocument/2006/relationships";

/// A document of one heading that reads `text`, its styles and notes in parts named `styles` and `notes`.
fn document(text: &str, [styles, notes]: [&str; 2]) -> Vec<u8> {
    let w = format!(
        r#"xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main" xmlns:w14="http://schemas.microsoft.com/office/word/2010/wordml" xmlns:r="{LINK}""#
    );
    let parts = [
        (
            "[Content_Types].xml".to_owned(),
            format!(
                r#"<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Override PartName="/word/document.xml" ContentType="{TYPE}.document.main+xml"/><Override PartName="/word/{styles}" ContentType="{TYPE}.styles+xml"/><Override PartName="/word/{notes}" ContentType="{TYPE}.footnotes+xml"/></Types>"#
            ),
        ),
        (
            "_rels/.rels".to_owned(),
            format!(
                r#"<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="r1" Type="{LINK}/officeDocument" Target="word/document.xml"/></Relationships>"#
            ),
        ),
        (
            "word/_rels/document.xml.rels".to_owned(),
            format!(
                r#"<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="r1" Type="{LINK}/styles" Target="{styles}"/><Relationship Id="r2" Type="{LINK}/footnotes" Target="{notes}"/></Relationships>"#
            ),
        ),
        (
            "word/document.xml".to_owned(),
            format!(
                r#"<w:document {w}><w:body><w:p w14:paraId="00000001"><w:pPr><w:pStyle w:val="Big"/></w:pPr><w:r><w:t>{text}</w:t></w:r></w:p><w:p w14:paraId="00000002"><w:r><w:t>Body</w:t></w:r><w:r><w:footnoteReference w:id="1"/></w:r></w:p></w:body></w:document>"#
            ),
        ),
        (
            format!("word/{styles}"),
            format!(
                r#"<w:styles {w}><w:style w:type="paragraph" w:styleId="Big"><w:name w:val="heading 1"/><w:pPr><w:outlineLvl w:val="0"/></w:pPr></w:style></w:styles>"#
            ),
        ),
        (
            format!("word/{notes}"),
            format!(
                r#"<w:footnotes {w}><w:footnote w:id="1"><w:p w14:paraId="00000003"><w:r><w:t>The note</w:t></w:r></w:p></w:footnote></w:footnotes>"#
            ),
        ),
    ];
    ooxml_opc::rezip_parts(&parts.map(|(name, xml)| (name, xml.into_bytes()))).unwrap()
}

const USUAL: [&str; 2] = ["styles.xml", "footnotes.xml"];
const OTHER: [&str; 2] = ["styles2.xml", "notes.xml"];

#[test]
fn a_document_reads_and_saves_alike_whatever_its_parts_are_named() {
    let [usual, other] = [USUAL, OTHER].map(|names| {
        let bytes = document("Title", names);
        let mut document = Document::open(&bytes).unwrap();
        let mut options = ExportOptions::new(RevisionView::Accepted);
        options.stories = Some(vec![StorySelection::Body, StorySelection::Footnotes]);
        let markdown = document.export_markdown(&options).unwrap();
        assert_eq!(document.save().unwrap(), bytes);
        document
            .replace_paragraph_text("00000001", "Other title")
            .unwrap();
        (format!("{markdown:?}"), parts_of(&document.save().unwrap()))
    });
    assert!(
        usual.0.contains("# Title") && usual.0.contains("The note"),
        "{}",
        usual.0
    );
    assert_eq!(usual, other);
}

#[test]
fn two_documents_compare_alike_whatever_their_parts_are_named() {
    let compared = |from: [&str; 2], to: [&str; 2], text: &str| {
        let options = CompareOptions::new("Reviewer", "2024-05-06T07:08:09Z");
        match compare_docx(&document("Title", from), &document(text, to), &options).unwrap() {
            CompareResult::Compared { docx, changes, .. } => (changes.len(), parts_of(&docx)),
            CompareResult::Refused { diagnostics } => panic!("{diagnostics:?}"),
        }
    };
    let usual = compared(USUAL, USUAL, "New title");
    assert!(usual.0 > 0);
    for (from, to) in [(OTHER, OTHER), (USUAL, OTHER), (OTHER, USUAL)] {
        assert_eq!(compared(from, to, "New title"), usual);
    }
    assert_eq!(compared(OTHER, USUAL, "Title").0, 0);
}
