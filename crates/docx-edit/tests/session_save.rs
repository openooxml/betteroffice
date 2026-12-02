use std::collections::BTreeMap;
use std::sync::Arc;

use docx_edit::save::session::{SessionSaveError, SessionSaveOptions, Unsupported};
use docx_edit::session::{EditSessionCore, Host};
use ooxml_fidelity::{element_census, losses};
use serde_json::Value;

const NS: &str = concat!(
    r#"xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main" "#,
    r#"xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships" "#,
    r#"xmlns:w14="http://schemas.microsoft.com/office/word/2010/wordml" "#,
    r#"xmlns:w15="http://schemas.microsoft.com/office/word/2012/wordml" "#,
    r#"xmlns:w16du="http://schemas.microsoft.com/office/word/2023/wordml/word16du" "#,
    r#"xmlns:mc="http://schemas.openxmlformats.org/markup-compatibility/2006" "#,
    r#"xmlns:wp="http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing" "#,
    r#"xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" "#,
    r#"xmlns:wps="http://schemas.microsoft.com/office/word/2010/wordprocessingShape" "#,
    r#"xmlns:v="urn:schemas-microsoft-com:vml" mc:Ignorable="w14 w15 w16du""#
);
const ALTERNATE: &str = r#"<w:r><mc:AlternateContent><mc:Choice Requires="wps"><w:drawing><wp:inline distT="0" distB="0" distL="0" distR="0"><wp:extent cx="914400" cy="457200"/><wp:docPr id="7" name="Box"/><a:graphic><a:graphicData uri="http://schemas.microsoft.com/office/word/2010/wordprocessingShape"><wps:wsp><wps:spPr/><wps:bodyPr/></wps:wsp></a:graphicData></a:graphic></wp:inline></w:drawing></mc:Choice><mc:Fallback><w:pict><v:rect style="width:72pt;height:36pt"/></w:pict></mc:Fallback></mc:AlternateContent></w:r>"#;
const UNTOUCHED: &str = r#"<w:p w14:paraId="1A000004" w14:textId="2B000004" w16du:dateUtc="2026-01-01T00:00:00Z"><w:r><w:t>Delta untouched</w:t></w:r></w:p>"#;
const SECTION: &str = r#"<w:sectPr><w:headerReference w:type="default" r:id="rIdHeader"/><w:pgSz w:w="12240" w:h="15840"/></w:sectPr>"#;
const TRACKED: &str = r#"<w:p w14:paraId="1A000030"><w:r><w:t xml:space="preserve">Zeta </w:t></w:r><w:ins w:id="11" w:author="Source" w:date="2025-01-01T00:00:00Z"><w:r><w:t>added</w:t></w:r></w:ins><w:del w:id="12" w:author="Source" w:date="2025-01-01T00:00:00Z"><w:r><w:delText>removed</w:delText></w:r></w:del><w:r><w:t xml:space="preserve"> tail</w:t></w:r></w:p>"#;
const REVIEWER: &str = "Reviewer";
const DATE: &str = "2026-01-01T00:00:00Z";
const HEADER: &str = r#"<w:p w14:paraId="1A000009"><w:r><w:t>Header text</w:t></w:r></w:p>"#;

fn body() -> String {
    [
        r#"<w:p w14:paraId="1A000001" w14:textId="2B000001"><w:pPr><w:rPr><w14:ligatures w14:val="standard"/></w:rPr></w:pPr><w:r><w:rPr><w:noProof/></w:rPr><w:t xml:space="preserve">Alpha first </w:t></w:r><w:r><w:t>paragraph</w:t></w:r></w:p>"#.to_owned(),
        format!(r#"<w:p w14:paraId="1A000002" w14:textId="2B000002"><w:r><w:t>Beta keeps a shape</w:t></w:r>{ALTERNATE}</w:p>"#),
        r#"<w:p w14:paraId="1A000003" w14:textId="2B000003"><w:r><w:rPr><w:b/><w15:collapsed/></w:rPr><w:t>Gamma bold</w:t></w:r></w:p>"#.to_owned(),
        r#"<w:p w14:paraId="1A000005" w14:textId="2B000005"><w:r><w:t>Epsilon plain</w:t></w:r></w:p>"#.to_owned(),
        UNTOUCHED.to_owned(),
    ]
    .concat()
}

fn package(body: &str) -> Vec<u8> {
    let parts = [
        (
            "[Content_Types].xml",
            r#"<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/><Override PartName="/word/document.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"/><Override PartName="/word/header1.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.header+xml"/></Types>"#.to_owned(),
        ),
        (
            "_rels/.rels",
            r#"<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="word/document.xml"/></Relationships>"#.to_owned(),
        ),
        (
            "word/_rels/document.xml.rels",
            r#"<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rIdHeader" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/header" Target="header1.xml"/></Relationships>"#.to_owned(),
        ),
        (
            "word/document.xml",
            format!(
                r#"<?xml version="1.0" encoding="UTF-8" standalone="yes"?><w:document {NS}><w:body>{body}{SECTION}</w:body></w:document>"#
            ),
        ),
        (
            "word/header1.xml",
            format!(r#"<?xml version="1.0" encoding="UTF-8" standalone="yes"?><w:hdr {NS}>{HEADER}</w:hdr>"#),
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

fn open(bytes: &[u8]) -> EditSessionCore {
    let host = Host::new(Arc::new(|| 0), Arc::new(|| 7), Arc::new(|| 0.0));
    let session = EditSessionCore::new(7, host);
    session.seed_from_docx(bytes, None).unwrap();
    session
}

fn key(session: &EditSessionCore, story: &str, prefix: &str) -> String {
    let paragraphs: Value = serde_json::from_str(&session.paragraphs(story).unwrap()).unwrap();
    paragraphs
        .as_array()
        .unwrap()
        .iter()
        .find(|paragraph| paragraph["text"].as_str().unwrap().starts_with(prefix))
        .unwrap()["paraId"]
        .as_str()
        .unwrap()
        .to_owned()
}

fn parts(bytes: &[u8]) -> BTreeMap<String, Vec<u8>> {
    ooxml_opc::unzip_parts(bytes).unwrap().into_iter().collect()
}

fn document_xml(bytes: &[u8]) -> String {
    String::from_utf8(parts(bytes).remove("word/document.xml").unwrap()).unwrap()
}

fn save(session: &EditSessionCore) -> docx_edit::save::session::SessionSave {
    session.save_docx(&SessionSaveOptions::default()).unwrap()
}

fn refusal(session: &EditSessionCore) -> Unsupported {
    match session.save_docx(&SessionSaveOptions::default()) {
        Err(SessionSaveError::Unsupported(what)) => what,
        other => panic!("expected a refusal, got {other:?}"),
    }
}

#[test]
fn unedited_session_saves_its_source_bytes() {
    let source = package(&body());
    let saved = save(&open(&source));
    assert_eq!(saved.bytes, source);
    assert!(saved.report.changed_parts.is_empty());
    assert!(saved.report.structure_dropped.is_empty());
}

#[test]
fn typing_splices_only_the_edited_paragraph() {
    let source = package(&body());
    let session = open(&source);
    let epsilon = key(&session, "body", "Epsilon");
    session
        .insert_text("body", &epsilon, 8, "typed ", None, None)
        .unwrap();
    let saved = save(&session);

    assert_eq!(saved.report.changed_parts, ["word/document.xml"]);
    assert!(saved.report.structure_dropped.is_empty());
    let (before, after) = (parts(&source), parts(&saved.bytes));
    for (name, bytes) in &before {
        if name != "word/document.xml" {
            assert_eq!(after.get(name), Some(bytes), "{name}");
        }
    }
    let xml = document_xml(&saved.bytes);
    let source_xml = document_xml(&source);
    let root = |xml: &str| xml[..xml.find("<w:body>").unwrap()].to_owned();
    assert_eq!(root(&xml), root(&source_xml));
    assert!(xml.contains("Epsilon typed plain"));
    assert!(xml.contains(&body().replace("Epsilon plain", "Epsilon typed plain")));
    let census = |parts: &BTreeMap<String, Vec<u8>>| {
        element_census(&parts.clone().into_iter().collect::<Vec<_>>()).unwrap()
    };
    assert_eq!(losses(&census(&before), &census(&after)), vec![]);
}

#[test]
fn structural_and_formatting_edits_keep_unknown_markup() {
    let source = package(&body());
    let session = open(&source);
    let gamma = key(&session, "body", "Gamma");
    let epsilon = key(&session, "body", "Epsilon");
    session
        .toggle_mark(
            "body",
            &epsilon,
            0,
            &epsilon,
            7,
            r#"{"type":"bold"}"#,
            None,
            None,
        )
        .unwrap();
    session
        .split_paragraph("body", &gamma, 5, None, None)
        .unwrap();
    let saved = save(&session);

    assert_eq!(saved.report.changed_parts, ["word/document.xml"]);
    let xml = document_xml(&saved.bytes);
    assert!(xml.contains(&format!(
        r#"<w:t>Beta keeps a shape</w:t></w:r>{ALTERNATE}</w:p>"#
    )));
    assert!(xml.contains("<w15:collapsed/>"));
    assert!(xml.contains(UNTOUCHED));
    let (before, after) = (parts(&source), parts(&saved.bytes));
    let census = |parts: &BTreeMap<String, Vec<u8>>| {
        element_census(&parts.clone().into_iter().collect::<Vec<_>>()).unwrap()
    };
    assert_eq!(losses(&census(&before), &census(&after)), vec![]);
}

#[test]
fn refuses_a_header_edit() {
    let session = open(&package(&body()));
    let header = session
        .story_ids()
        .into_iter()
        .find(|id| id.starts_with("hf:"))
        .unwrap();
    let paragraph = key(&session, &header, "Header");
    session
        .insert_text(&header, &paragraph, 0, "New ", None, None)
        .unwrap();
    assert_eq!(
        refusal(&session),
        Unsupported::Part {
            part: "word/header1.xml".to_owned()
        }
    );
}

#[test]
fn refuses_comments() {
    let session = open(&package(&body()));
    let alpha = key(&session, "body", "Alpha");
    let range = serde_json::json!([{
        "story": "body",
        "startPara": alpha,
        "startOffset": 0,
        "endPara": alpha,
        "endOffset": 5,
    }]);
    session
        .add_comment(
            &range.to_string(),
            "Reviewer",
            "2026-01-01T00:00:00Z",
            "\"Note\"",
        )
        .unwrap();
    assert_eq!(refusal(&session), Unsupported::Comments);
}

#[test]
fn refuses_an_edit_inside_a_table_cell() {
    let table = r#"<w:tbl><w:tblGrid><w:gridCol w:w="4000"/></w:tblGrid><w:tr><w:tc><w:tcPr><w:tcW w:w="4000" w:type="dxa"/></w:tcPr><w:p w14:paraId="1A000010"><w:r><w:t>Cell text</w:t></w:r></w:p></w:tc></w:tr></w:tbl>"#;
    let session = open(&package(&format!("{}{table}", body())));
    let cell = session
        .story_ids()
        .into_iter()
        .find(|id| {
            serde_json::from_str::<Value>(&session.paragraphs(id).unwrap())
                .unwrap()
                .to_string()
                .contains("Cell text")
                && id != "body"
        })
        .unwrap();
    let paragraph = key(&session, &cell, "Cell");
    session
        .insert_text(&cell, &paragraph, 0, "New ", None, None)
        .unwrap();
    assert!(matches!(
        session.save_docx(&SessionSaveOptions::default()),
        Err(SessionSaveError::Unsupported(_))
    ));
}

#[test]
fn refuses_typing_beside_a_shape() {
    let session = open(&package(&body()));
    let beta = key(&session, "body", "Beta");
    session
        .insert_text("body", &beta, 4, " still", None, None)
        .unwrap();
    assert!(matches!(
        refusal(&session),
        Unsupported::Paragraph { ref kind, .. } if kind == "shape"
    ));
}

#[test]
fn typing_beside_a_field_keeps_its_field_characters() {
    let field = r#"<w:p w14:paraId="1A000020"><w:r><w:t xml:space="preserve">Page </w:t></w:r><w:r><w:fldChar w:fldCharType="begin" w:dirty="true"/></w:r><w:r><w:instrText xml:space="preserve"> PAGE </w:instrText></w:r><w:r><w:fldChar w:fldCharType="separate"/></w:r><w:r><w:t>2</w:t></w:r><w:r><w:fldChar w:fldCharType="end"/></w:r></w:p>"#;
    let source = package(&format!("{}{field}", body()));
    let session = open(&source);
    let page = key(&session, "body", "Page");
    session
        .insert_text("body", &page, 0, "On ", None, None)
        .unwrap();
    let saved = save(&session);

    let xml = document_xml(&saved.bytes);
    assert!(xml.contains("On Page "));
    assert!(xml.contains(r#"w:dirty="true""#));
    let (before, after) = (parts(&source), parts(&saved.bytes));
    let census = |parts: &BTreeMap<String, Vec<u8>>| {
        element_census(&parts.clone().into_iter().collect::<Vec<_>>()).unwrap()
    };
    assert_eq!(losses(&census(&before), &census(&after)), vec![]);
}

#[test]
fn refuses_final_section_margins() {
    let session = open(&package(&body()));
    assert!(
        session
            .set_section_margins("final", r#"{"marginLeft":2880}"#)
            .unwrap()
    );
    assert_eq!(refusal(&session), Unsupported::Sections);
}

#[test]
fn refuses_part_metadata() {
    let session = open(&package(&body()));
    session
        .set_part_metadata(
            r#"{"body":{"finalSectionProperties":{"marginLeft":2880}}}"#,
            "[]",
        )
        .unwrap();
    assert_eq!(refusal(&session), Unsupported::PackageMetadata);
}

#[test]
fn refuses_document_metadata() {
    let session = open(&package(&body()));
    session
        .set_document_property("metadata", r#"{"marginLeft":2880}"#)
        .unwrap();
    assert_eq!(refusal(&session), Unsupported::PackageMetadata);
}

#[test]
fn refuses_a_section_break() {
    let session = open(&package(&body()));
    let epsilon = key(&session, "body", "Epsilon");
    session
        .insert_section_break("body", &epsilon, 3, "nextPage")
        .unwrap();
    assert!(matches!(
        refusal(&session),
        Unsupported::Paragraph { ref kind, .. } if kind == "sectionBreak"
    ));
}

#[test]
fn refuses_a_table_property_edit() {
    let table = r#"<w:tbl><w:tblPr><w:tblW w:w="4000" w:type="dxa"/></w:tblPr><w:tblGrid><w:gridCol w:w="4000"/></w:tblGrid><w:tr><w:tc><w:tcPr><w:tcW w:w="4000" w:type="dxa"/></w:tcPr><w:p w14:paraId="1A000010"><w:r><w:t>Cell text</w:t></w:r></w:p></w:tc></w:tr></w:tbl>"#;
    let session = open(&package(&format!("{}{table}", body())));
    session
        .set_table_width(r#"{"story":"body","tableIndex":0}"#, 6000.0)
        .unwrap();
    assert_eq!(refusal(&session), Unsupported::NestedParagraph);
}

fn suggesting() -> (Option<String>, Option<String>) {
    (Some(REVIEWER.to_owned()), Some(DATE.to_owned()))
}

fn revision_ids(bytes: &[u8]) -> Vec<(&'static str, u32)> {
    let mut ids = Vec::new();
    for xml in parts(bytes).into_values() {
        let xml = String::from_utf8_lossy(&xml).into_owned();
        for tag in ["<w:ins ", "<w:del ", "<w:moveFrom ", "<w:moveTo "] {
            for (start, _) in xml.match_indices(tag) {
                let element = &xml[start..start + xml[start..].find('>').unwrap()];
                let id = element.split(r#"w:id=""#).nth(1).unwrap();
                ids.push((tag, id[..id.find('"').unwrap()].parse().unwrap()));
            }
        }
    }
    ids
}

fn assert_lossless_save(source: &[u8], saved: &[u8]) {
    assert_save_losing(source, saved, &[]);
}

fn assert_save_losing(source: &[u8], saved: &[u8], resolved: &[&str]) {
    let (before, after) = (parts(source), parts(saved));
    for (name, bytes) in &before {
        if name != "word/document.xml" {
            assert_eq!(after.get(name), Some(bytes), "{name}");
        }
    }
    let census = |parts: &BTreeMap<String, Vec<u8>>| {
        element_census(&parts.clone().into_iter().collect::<Vec<_>>()).unwrap()
    };
    let lost: Vec<_> = losses(&census(&before), &census(&after))
        .into_iter()
        .filter(|loss| !resolved.contains(&loss.local.as_str()))
        .collect();
    assert_eq!(lost, vec![]);
    let ids = revision_ids(saved);
    let unique: std::collections::BTreeSet<_> = ids.iter().collect();
    assert_eq!(unique.len(), ids.len(), "{ids:?}");
}

fn tracked_session(source: &[u8]) -> (EditSessionCore, String) {
    let session = open(source);
    let zeta = key(&session, "body", "Zeta");
    (session, zeta)
}

fn change_range(paragraph: &str, start: u32, end: u32) -> String {
    serde_json::json!({
        "story": "body",
        "startPara": paragraph,
        "startOffset": start,
        "endPara": paragraph,
        "endOffset": end,
    })
    .to_string()
}

#[test]
fn writes_a_suggested_insertion() {
    let source = package(&format!("{}{TRACKED}", body()));
    let session = open(&source);
    let epsilon = key(&session, "body", "Epsilon");
    let (author, date) = suggesting();
    session
        .insert_text("body", &epsilon, 8, "typed ", author, date)
        .unwrap();
    let saved = save(&session);

    assert_eq!(saved.report.changed_parts, ["word/document.xml"]);
    let xml = document_xml(&saved.bytes);
    assert!(xml.contains(&format!(
        r#"<w:ins w:id="13" w:author="{REVIEWER}" w:date="{DATE}"><w:r><w:t xml:space="preserve">typed </w:t></w:r></w:ins>"#
    )), "{xml}");
    assert!(xml.contains(TRACKED));
    assert!(xml.contains(UNTOUCHED));
    assert_lossless_save(&source, &saved.bytes);
}

#[test]
fn writes_a_suggested_deletion() {
    let source = package(&body());
    let session = open(&source);
    let epsilon = key(&session, "body", "Epsilon");
    let (author, date) = suggesting();
    session
        .delete_range("body", &epsilon, 0, &epsilon, 8, author, date)
        .unwrap();
    let saved = save(&session);

    let xml = document_xml(&saved.bytes);
    assert!(xml.contains(&format!(
        r#"<w:del w:id="1" w:author="{REVIEWER}" w:date="{DATE}"><w:r><w:delText xml:space="preserve">Epsilon </w:delText></w:r></w:del>"#
    )), "{xml}");
    assert!(xml.contains("<w:t>plain</w:t>"), "{xml}");
    assert_lossless_save(&source, &saved.bytes);
}

#[test]
fn writes_a_suggested_replacement() {
    let source = package(&format!("{}{TRACKED}", body()));
    let session = open(&source);
    let epsilon = key(&session, "body", "Epsilon");
    let (author, date) = suggesting();
    session
        .replace_range("body", &epsilon, 0, &epsilon, 7, "Omega", author, date)
        .unwrap();
    let saved = save(&session);

    let xml = document_xml(&saved.bytes);
    assert!(xml.contains(&format!(
        r#"<w:del w:id="13" w:author="{REVIEWER}" w:date="{DATE}"><w:r><w:delText>Epsilon</w:delText></w:r></w:del><w:ins w:id="13" w:author="{REVIEWER}" w:date="{DATE}"><w:r><w:t>Omega</w:t></w:r></w:ins>"#
    )), "{xml}");
    assert!(xml.contains(TRACKED));
    assert_lossless_save(&source, &saved.bytes);
}

#[test]
fn keeps_source_revisions_in_an_edited_paragraph() {
    let source = package(&format!("{}{TRACKED}", body()));
    let (session, zeta) = tracked_session(&source);
    session
        .insert_text("body", &zeta, 0, "New ", None, None)
        .unwrap();
    let saved = save(&session);

    let xml = document_xml(&saved.bytes);
    assert!(xml.contains("New Zeta "), "{xml}");
    assert!(xml.contains(r#"<w:ins w:id="11" w:author="Source" w:date="2025-01-01T00:00:00Z"><w:r><w:t>added</w:t></w:r></w:ins>"#), "{xml}");
    assert!(xml.contains(r#"<w:del w:id="12" w:author="Source" w:date="2025-01-01T00:00:00Z"><w:r><w:delText>removed</w:delText></w:r></w:del>"#), "{xml}");
    assert_lossless_save(&source, &saved.bytes);
}

#[test]
fn accepts_and_rejects_source_revisions() {
    for (accept, range, expected) in [
        (true, (5, 10), "Zeta added"),
        (false, (5, 10), "Zeta "),
        (true, (10, 17), "Zeta "),
        (false, (10, 17), "removed"),
    ] {
        let source = package(&format!("{}{TRACKED}", body()));
        let (session, zeta) = tracked_session(&source);
        let target = change_range(&zeta, range.0, range.1);
        if accept {
            session.accept_change(&target).unwrap();
        } else {
            session.reject_change(&target).unwrap();
        }
        let saved = save(&session);

        let xml = document_xml(&saved.bytes);
        let paragraph = &xml[xml.find(r#"w14:paraId="1A000030""#).unwrap()..];
        let paragraph = &paragraph[..paragraph.find("</w:p>").unwrap()];
        let text: String = paragraph
            .split("<w:t")
            .skip(1)
            .map(|run| &run[run.find('>').unwrap() + 1..run.find("</w:t>").unwrap()])
            .collect();
        assert!(text.contains(expected), "{accept} {range:?}: {paragraph}");
        assert_eq!(
            paragraph.contains("<w:ins "),
            range == (10, 17),
            "{accept} {range:?}: {paragraph}"
        );
        assert_eq!(
            paragraph.contains("<w:del "),
            range == (5, 10),
            "{accept} {range:?}: {paragraph}"
        );
        assert_save_losing(&source, &saved.bytes, &["ins", "del", "r", "t", "delText"]);
    }
}

#[test]
fn refuses_an_edit_beside_a_field_spanning_paragraphs() {
    let field = r#"<w:p w14:paraId="1A000040"><w:r><w:t xml:space="preserve">Nested </w:t></w:r><w:r><w:fldChar w:fldCharType="begin"/></w:r><w:r><w:instrText xml:space="preserve"> IF 1 = 1 </w:instrText></w:r></w:p><w:p w14:paraId="1A000041"><w:r><w:fldChar w:fldCharType="separate"/></w:r><w:r><w:t>yes</w:t></w:r><w:r><w:fldChar w:fldCharType="end"/></w:r></w:p>"#;
    let session = open(&package(&format!("{}{field}", body())));
    let nested = key(&session, "body", "Nested");
    session
        .insert_text("body", &nested, 3, "Q9Z", None, None)
        .unwrap();
    assert!(matches!(
        refusal(&session),
        Unsupported::Paragraph { ref kind, .. } if kind == "spanningField"
    ));
}
