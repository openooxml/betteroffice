mod common;

use std::sync::Arc;

use betteroffice_docx::{
    BlockContent, Document, EditCtx, InlineNode, ParagraphContent, RunContent, SaveOptions,
    get_paragraph_text,
};
use common::{W, W14, parts_of, with_document_xml};
use sha2::{Digest, Sha256};

const BODY: &str = "word/document.xml";
const CORE: &str = "docProps/core.xml";
const PARAGRAPH_ID: &str = "1A000001";
const EDITED: &str = "Edited text";
const NOW: &str = "2030-01-02T03:04:05.000Z";
const REL: &str = "http://schemas.openxmlformats.org/officeDocument/2006/relationships";
const PKG_REL: &str = "http://schemas.openxmlformats.org/package/2006/relationships";

fn fixture() -> Vec<u8> {
    let types = r#"<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">
        <Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>
        <Default Extension="xml" ContentType="application/xml"/>
        <Override PartName="/word/document.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"/>
        <Override PartName="/word/header1.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.header+xml"/>
        <Override PartName="/word/footnotes.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.footnotes+xml"/>
        <Override PartName="/docProps/core.xml" ContentType="application/vnd.openxmlformats-package.core-properties+xml"/>
    </Types>"#;
    let root_rels = format!(
        r#"<Relationships xmlns="{PKG_REL}">
            <Relationship Id="rId1" Type="{REL}/officeDocument" Target="{BODY}"/>
            <Relationship Id="rId2" Type="{PKG_REL}/metadata/core-properties" Target="{CORE}"/>
        </Relationships>"#
    );
    let document_rels = format!(
        r#"<Relationships xmlns="{PKG_REL}">
            <Relationship Id="rId1" Type="{REL}/header" Target="header1.xml"/>
            <Relationship Id="rId2" Type="{REL}/footnotes" Target="footnotes.xml"/>
        </Relationships>"#
    );
    let body = format!(
        r#"<w:document xmlns:w="{W}" xmlns:w14="{W14}" xmlns:r="{REL}"><w:body>
            <w:p w14:paraId="{PARAGRAPH_ID}"><w:r><w:t>By ID</w:t></w:r></w:p>
            <w:p><w:r><w:t>By index</w:t></w:r></w:p>
            <w:p w14:paraId="1A000003">
                <w:moveFromRangeStart w:id="1" w:name="move" w:author="Ada"/>
                <w:moveFrom w:id="2" w:author="Ada"><w:r><w:delText>Moved</w:delText></w:r></w:moveFrom>
                <w:moveFromRangeEnd w:id="1"/>
            </w:p>
            <w:p w14:paraId="1A000004">
                <w:moveToRangeStart w:id="3" w:name="move" w:author="Ada"/>
                <w:moveTo w:id="4" w:author="Ada"><w:r><w:t>Moved</w:t></w:r></w:moveTo>
                <w:moveToRangeEnd w:id="3"/>
            </w:p>
            <w:p w14:paraId="1A000005">
                <w:ins w:id="12" w:author="Ada"><w:r><w:t>First</w:t></w:r></w:ins>
                <w:ins w:id="12" w:author="Bob"><w:r><w:t>Second</w:t></w:r></w:ins>
            </w:p>
            <w:p w14:paraId="1A000006"><w:r><w:footnoteReference w:id="1"/></w:r></w:p>
            <w:sectPr><w:headerReference w:type="default" r:id="rId1"/></w:sectPr>
        </w:body></w:document>"#
    );
    let header = format!(
        r#"<w:hdr xmlns:w="{W}" xmlns:w14="{W14}"><w:p w14:paraId="1A000007">
            <w:ins w:id="21" w:author="Ada"><w:r><w:t>Header revision</w:t></w:r></w:ins>
        </w:p></w:hdr>"#
    );
    let footnotes = format!(
        r#"<w:footnotes xmlns:w="{W}" xmlns:w14="{W14}"><w:footnote w:id="1">
            <w:p w14:paraId="1A000008">
                <w:ins w:id="31" w:author="Ada"><w:r><w:t>Footnote revision</w:t></w:r></w:ins>
            </w:p>
        </w:footnote></w:footnotes>"#
    );
    let core = r#"<cp:coreProperties xmlns:cp="http://schemas.openxmlformats.org/package/2006/metadata/core-properties"
        xmlns:dcterms="http://purl.org/dc/terms/" xmlns:xsi="http://www.w3.org/2001/XMLSchema-instance">
        <dcterms:modified xsi:type="dcterms:W3CDTF">2024-01-02T03:04:05.000Z</dcterms:modified>
        <cp:lastModifiedBy>Before</cp:lastModifiedBy>
    </cp:coreProperties>"#;
    let parts = [
        ("[Content_Types].xml", types),
        ("_rels/.rels", &root_rels),
        ("word/_rels/document.xml.rels", &document_rels),
        (BODY, &body),
        ("word/header1.xml", &header),
        ("word/footnotes.xml", &footnotes),
        (CORE, core),
    ];
    let parts: Vec<_> = parts
        .into_iter()
        .map(|(name, xml)| (name.to_owned(), xml.as_bytes().to_vec()))
        .collect();
    ooxml_opc::rezip_parts(&parts).unwrap()
}

fn print_digest(name: &str, bytes: &[u8]) {
    println!("PARITY {name} {:x}", Sha256::digest(bytes));
}

fn check_text(name: &str, bytes: &[u8], index: usize) {
    let reopened = Document::open(bytes).unwrap();
    assert_eq!(get_paragraph_text(reopened.paragraphs()[index]), EDITED);
    print_digest(name, bytes);
}

fn part_xml(bytes: &[u8], path: &str) -> String {
    let (_, part) = parts_of(bytes)
        .into_iter()
        .find(|(name, _)| name == path)
        .unwrap();
    String::from_utf8(part).unwrap()
}

fn stamp_options() -> SaveOptions {
    SaveOptions {
        now: NOW.to_owned(),
        update_modified_date: true,
        modified_by: Some("Parity author".to_owned()),
    }
}

fn check_stamp(name: &str, bytes: &[u8]) {
    let core = part_xml(bytes, CORE);
    assert!(core.contains(NOW), "{core}");
    assert!(core.contains("Parity author"), "{core}");
    print_digest(name, bytes);
}

#[test]
fn replace_paragraph_text() {
    let mut document = Document::open(&fixture()).unwrap();
    document
        .replace_paragraph_text(PARAGRAPH_ID, EDITED)
        .unwrap();
    check_text("replace_paragraph_text", &document.save().unwrap(), 0);
}

#[test]
fn replace_paragraph_text_with() {
    let mut document = Document::open(&fixture()).unwrap();
    let context = EditCtx::local("Parity author", NOW);
    document
        .replace_paragraph_text_with(PARAGRAPH_ID, EDITED, 7, &context)
        .unwrap();
    check_text("replace_paragraph_text_with", &document.save().unwrap(), 0);
}

#[test]
fn replace_paragraph_text_at() {
    let mut document = Document::open(&fixture()).unwrap();
    document.replace_paragraph_text_at(1, EDITED).unwrap();
    check_text("replace_paragraph_text_at", &document.save().unwrap(), 1);
}

#[test]
fn replace_paragraph_text_at_with() {
    let mut document = Document::open(&fixture()).unwrap();
    let context = EditCtx::local("Parity author", NOW);
    document
        .replace_paragraph_text_at_with(1, EDITED, 7, &context)
        .unwrap();
    check_text(
        "replace_paragraph_text_at_with",
        &document.save().unwrap(),
        1,
    );
}

#[test]
fn replace_text_box() {
    let text_box = r#"<w:p><w:r><w:drawing>
        <wp:inline xmlns:wp="http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing">
            <wp:extent cx="914400" cy="457200"/><wp:docPr id="1" name="Text box"/>
            <a:graphic xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main">
                <a:graphicData uri="http://schemas.microsoft.com/office/word/2010/wordprocessingShape">
                    <wps:wsp xmlns:wps="http://schemas.microsoft.com/office/word/2010/wordprocessingShape">
                        <wps:cNvSpPr txBox="1"/>
                        <wps:spPr><a:prstGeom prst="rect"><a:avLst/></a:prstGeom></wps:spPr>
                        <wps:txbx><w:txbxContent><w:p w14:paraId="1A000009">
                            <w:r><w:t>Boxed</w:t></w:r>
                        </w:p></w:txbxContent></wps:txbx>
                        <wps:bodyPr/>
                    </wps:wsp>
                </a:graphicData>
            </a:graphic>
        </wp:inline>
    </w:drawing></w:r></w:p>"#;
    let source = with_document_xml(&fixture(), |xml| {
        xml.replacen("<w:sectPr>", &format!("{text_box}<w:sectPr>"), 1)
    });
    let mut document = Document::open(&source).unwrap();
    document.replace_paragraph_text("1A000009", EDITED).unwrap();
    let saved = document.save().unwrap();
    let body = part_xml(&saved, BODY);
    assert!(body.contains(EDITED), "{body}");
    print_digest("replace_text_box", &saved);
}

#[test]
fn model_mut_then_save() {
    let mut document = Document::open(&fixture()).unwrap();
    let BlockContent::Paragraph(paragraph) = &mut document.model_mut().body.content[0] else {
        panic!("expected a paragraph");
    };
    let ParagraphContent::Inline(InlineNode::Run(run)) = &mut Arc::make_mut(paragraph).content[0]
    else {
        panic!("expected a run");
    };
    let RunContent::Text { text, .. } = &mut run.content[0] else {
        panic!("expected text");
    };
    *text = EDITED.to_owned();
    check_text("model_mut_then_save", &document.save().unwrap(), 0);
}

#[test]
fn plain_save() {
    let source = fixture();
    let saved = Document::open(&source).unwrap().save().unwrap();
    assert_eq!(saved, source);
    print_digest("plain_save", &saved);
}

#[test]
fn save_with_options() {
    let document = Document::open(&fixture()).unwrap();
    let saved = document.save_with_options(stamp_options()).unwrap();
    check_stamp("save_with_options", &saved);
}

#[test]
fn save_report() {
    let source = fixture();
    let saved = Document::open(&source).unwrap().save_report().unwrap();
    assert_eq!(saved.bytes, source);
    print_digest("save_report", &saved.bytes);
}

#[test]
fn save_report_with_options() {
    let document = Document::open(&fixture()).unwrap();
    let saved = document.save_report_with_options(stamp_options()).unwrap();
    check_stamp("save_report_with_options", &saved.bytes);
}
