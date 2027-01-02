//! A document whose content controls hold text alone in two paragraphs: what may be edited in it,
//! and that each save writes those as one paragraph.

use std::collections::BTreeMap;

use betteroffice_docx::{
    ChangeTarget, CompareOptions, CompareResult, Document, EditRequest, compare_docx,
};
use docx_edit::save::session::SessionSaveOptions;
use docx_edit::{EditCtx, EditingDoc, FormatPolicy, Position, seed_from_docx};
use serde_json::{Value, json};

const DATE: &str = "2026-01-01T00:00:00Z";
const LAST: &str = "1A000009";

fn line(id: &str, text: &str) -> String {
    format!(r#"<w:p w14:paraId="{id}"><w:r><w:t>{text}</w:t></w:r></w:p>"#)
}

fn control(lines: &str) -> String {
    format!("<w:sdt><w:sdtPr><w:text/></w:sdtPr><w:sdtContent>{lines}</w:sdtContent></w:sdt>")
}

fn package(last: &str) -> Vec<u8> {
    package_of(last, true)
}

/// The control in the body and in the header, and a line behind it that reads `last`. The prefix of
/// the paragraph IDs is declared by the root of a part or by each line.
fn package_of(last: &str, by_the_root: bool) -> Vec<u8> {
    let namespaces = concat!(
        r#"xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main" "#,
        r#"xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships" "#,
        r#"xmlns:w14="http://schemas.microsoft.com/office/word/2010/wordml""#
    );
    let body = control(&(line("1A000001", "title") + &line("1A000002", "more")));
    let header = control(&(line("1A000011", "title") + &line("1A000012", "more")));
    let last = line(LAST, last);
    let relationships = "http://schemas.openxmlformats.org/package/2006/relationships";
    let office = "http://schemas.openxmlformats.org/officeDocument/2006/relationships";
    let kind = "application/vnd.openxmlformats-officedocument.wordprocessingml";
    let parts = [
        (
            "[Content_Types].xml",
            format!(
                concat!(
                    r#"<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">"#,
                    r#"<Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>"#,
                    r#"<Override PartName="/word/document.xml" ContentType="{kind}.document.main+xml"/>"#,
                    r#"<Override PartName="/word/header1.xml" ContentType="{kind}.header+xml"/></Types>"#
                ),
                kind = kind
            ),
        ),
        (
            "_rels/.rels",
            format!(
                r#"<Relationships xmlns="{relationships}"><Relationship Id="rId1" Type="{office}/officeDocument" Target="word/document.xml"/></Relationships>"#
            ),
        ),
        (
            "word/_rels/document.xml.rels",
            format!(
                r#"<Relationships xmlns="{relationships}"><Relationship Id="rId1" Type="{office}/header" Target="header1.xml"/></Relationships>"#
            ),
        ),
        (
            "word/document.xml",
            format!(
                r#"<w:document {namespaces}><w:body>{body}{last}<w:sectPr><w:headerReference w:type="default" r:id="rId1"/></w:sectPr></w:body></w:document>"#
            ),
        ),
        (
            "word/header1.xml",
            format!(
                "<w:hdr {namespaces}>{header}{}</w:hdr>",
                line("1A000019", "")
            ),
        ),
    ];
    let parts = parts.map(|(path, mut xml)| {
        if !by_the_root {
            let declared = r#"xmlns:w14="http://schemas.microsoft.com/office/word/2010/wordml""#;
            let by_the_line = format!("<w:p {declared} w14:paraId");
            xml = xml
                .replace(declared, "")
                .replace("<w:p w14:paraId", &by_the_line);
        }
        (path.to_owned(), xml.into_bytes())
    });
    ooxml_opc::rezip_parts(&parts).unwrap()
}

/// The paragraphs of the control in the body and of the one in the header.
fn lines(saved: &[u8]) -> [usize; 2] {
    let parts: BTreeMap<_, _> = ooxml_opc::unzip_parts(saved).unwrap().into_iter().collect();
    ["word/document.xml", "word/header1.xml"].map(|path| {
        let xml = std::str::from_utf8(&parts[path]).unwrap();
        let (_, content) = xml.split_once("<w:sdtContent>").unwrap();
        let (content, _) = content.split_once("</w:sdtContent>").unwrap();
        assert!(content.contains("title") && content.contains("more"));
        content.matches("</w:p>").count()
    })
}

fn edit(document: &mut Document, step: Value) -> Vec<String> {
    let version = document.version();
    let request = json!({ "expectVersion": version.as_str(), "steps": [step] });
    let request = EditRequest::from_json(&request.to_string())
        .unwrap()
        .unwrap();
    let applied = document.apply_edits(&request).unwrap().unwrap();
    assert!(applied.applied);
    applied.receipts[0].revision_ids.clone()
}

fn last() -> Value {
    json!({ "kind": "paragraph", "story": "body", "paraId": LAST })
}

#[test]
fn edits_changes_and_updates_are_taken_and_saved() {
    let source = package("last");
    let mut document = Document::open(&source).unwrap();
    edit(
        &mut document,
        json!({ "op": "insertText", "target": last(), "at": "end", "text": "!" }),
    );
    assert_eq!(lines(&document.save().unwrap()), [1, 1]);
    let suggest = json!({ "author": "Ada", "date": DATE });
    let step = json!({ "op": "replaceText", "target": last(), "text": "next", "suggest": suggest });
    let mut rejected = Document::open(&source).unwrap();
    for (document, accept) in [(&mut document, true), (&mut rejected, false)] {
        let revisions = edit(document, step.clone());
        let change = ChangeTarget::Revision(revisions[0].clone());
        match accept {
            true => document.accept_change(&change).unwrap(),
            false => document.reject_change(&change).unwrap(),
        };
        assert_eq!(lines(&document.save().unwrap()), [1, 1]);
    }
}

#[test]
fn a_document_takes_the_update_of_another_one() {
    let source = package("last");
    let mut ours = Document::open_collaborative(&source, 7).unwrap();
    let mut theirs = Document::open_collaborative(&source, 8).unwrap();
    let text = json!({ "op": "insertText", "target": last(), "at": "end", "text": "!" });
    edit(&mut theirs, text);
    let held = ours.encode_state_vector_v1().unwrap();
    let update = theirs.encode_diff_v1(&held).unwrap();
    assert!(ours.apply_update_v1(&update).unwrap());
    assert_eq!(lines(&ours.save().unwrap()), [1, 1]);
}

#[test]
fn a_comparison_keeps_the_lines_of_the_original() {
    let (original, revised) = (package("last"), package("final"));
    let options = CompareOptions::new("Ada", DATE);
    let compared = compare_docx(&original, &revised, &options).unwrap();
    let CompareResult::Compared { docx, .. } = compared else {
        panic!("the comparison is refused");
    };
    assert_eq!(lines(&docx), [2, 2]);
}

#[test]
fn every_save_of_an_edit_writes_one_paragraph() {
    for by_the_root in [true, false] {
        let source = package_of("last", by_the_root);
        assert_eq!(lines(&source), [2, 2]);
        let mut document = Document::open(&source).unwrap();
        assert_eq!(document.save().unwrap(), source);
        document.replace_paragraph_text(LAST, "next").unwrap();
        assert_eq!(lines(&document.save().unwrap()), [1, 1]);

        let session = EditingDoc::new(4242);
        seed_from_docx(&session, &source).unwrap();
        let options = SessionSaveOptions::default();
        assert_eq!(session.save_docx().unwrap().bytes, source);
        let end = session.story_len("body").unwrap() - 1;
        let context = EditCtx::local("", "");
        let at = Position::new("body", end);
        session
            .insert_text(&context, at, "!", FormatPolicy::Inherit)
            .unwrap();
        let saved = session.save_docx_with_options(&options).unwrap();
        assert_eq!(lines(&saved.bytes), [1, 1]);
        let changed = ["word/document.xml", "word/header1.xml"];
        assert_eq!(saved.report.changed_parts, changed);
    }
}
