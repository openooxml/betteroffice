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
    eprintln!("{}", session.paragraphs("body").unwrap());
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
fn refuses_a_tracked_insertion() {
    let session = open(&package(&body()));
    let alpha = key(&session, "body", "Alpha");
    session
        .insert_text(
            "body",
            &alpha,
            0,
            "Suggested ",
            Some("Reviewer".to_owned()),
            Some("2026-01-01T00:00:00Z".to_owned()),
        )
        .unwrap();
    assert!(matches!(
        refusal(&session),
        Unsupported::Paragraph { ref kind, .. } if kind == "ins"
    ));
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

const TWO_CELL_TABLE: &str = r#"<w:tbl><w:tblGrid><w:gridCol w:w="4000"/></w:tblGrid><w:tr><w:tc><w:tcPr><w:tcW w:w="4000" w:type="dxa"/></w:tcPr><w:p w14:paraId="1A000010"><w:r><w:t>Cell one</w:t></w:r></w:p><w:p w14:paraId="1A000011"><w:r><w:t>Cell two</w:t></w:r></w:p></w:tc></w:tr></w:tbl>"#;

fn body_with_table() -> String {
    body().replacen("</w:p>", &format!("</w:p>{TWO_CELL_TABLE}"), 1)
}

fn cell_story(session: &EditSessionCore) -> String {
    session
        .story_ids()
        .into_iter()
        .find(|id| id != "body" && session.paragraphs(id).unwrap().contains("Cell one"))
        .unwrap()
}

#[test]
fn removes_a_body_paragraph_beside_an_untouched_table() {
    let source = package(&body_with_table());
    let session = open(&source);
    let gamma = key(&session, "body", "Gamma");
    let epsilon = key(&session, "body", "Epsilon");
    session
        .delete_range("body", &gamma, 0, &epsilon, 0, None, None)
        .unwrap();
    let xml = document_xml(&save(&session).bytes);

    assert!(!xml.contains("Gamma bold"));
    assert!(xml.contains("Epsilon plain"));
    assert!(xml.contains(TWO_CELL_TABLE));
}

#[test]
fn refuses_removing_a_paragraph_inside_a_table_cell() {
    let session = open(&package(&body_with_table()));
    let cell = cell_story(&session);
    let (one, two) = (
        key(&session, &cell, "Cell one"),
        key(&session, &cell, "Cell two"),
    );
    session
        .delete_range(&cell, &one, 8, &two, 8, None, None)
        .unwrap();
    assert_eq!(refusal(&session), Unsupported::NestedParagraph);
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

const TABBED: &str = r#"<w:p w14:paraId="1A000030"><w:r><w:t>Zeta</w:t></w:r><w:r><w:tab/></w:r><w:r><w:t>tabbed</w:t></w:r></w:p>"#;

fn refuses_an_unsourced(kind: &str, session: &EditSessionCore) {
    assert!(matches!(
        refusal(session),
        Unsupported::Paragraph { kind: ref refused, .. } if refused == kind
    ));
}

#[test]
fn refuses_a_tab_typed_into_a_paragraph_without_tabs() {
    let session = open(&package(&body()));
    let epsilon = key(&session, "body", "Epsilon");
    session
        .insert_text("body", &epsilon, 0, "A\tB", None, None)
        .unwrap();
    refuses_an_unsourced("unsourcedTab", &session);
}

#[test]
fn refuses_a_tab_typed_into_a_new_paragraph() {
    let session = open(&package(&body()));
    let epsilon = key(&session, "body", "Epsilon");
    let split: Value = serde_json::from_str(
        &session
            .split_paragraph("body", &epsilon, 13, None, None)
            .unwrap(),
    )
    .unwrap();
    let second = split["secondParaId"].as_str().unwrap();
    session
        .insert_text("body", second, 0, "A\tB", None, None)
        .unwrap();
    refuses_an_unsourced("unsourcedTab", &session);
}

#[test]
fn refuses_a_second_tab_beside_a_source_tab() {
    let session = open(&package(&format!("{}{TABBED}", body())));
    let zeta = key(&session, "body", "Zeta");
    session
        .insert_text("body", &zeta, 0, "\t", None, None)
        .unwrap();
    refuses_an_unsourced("unsourcedTab", &session);
}

#[test]
fn typing_beside_a_source_tab_keeps_it() {
    let session = open(&package(&format!("{}{TABBED}", body())));
    let zeta = key(&session, "body", "Zeta");
    session
        .insert_text("body", &zeta, 0, "New ", None, None)
        .unwrap();
    let xml = document_xml(&save(&session).bytes);
    assert!(xml.contains("<w:tab/>"));
    assert!(xml.contains("New Zeta"));
}

#[test]
fn refuses_a_new_line_break() {
    let session = open(&package(&body()));
    let epsilon = key(&session, "body", "Epsilon");
    session
        .insert_line_break("body", &epsilon, 3, None, None)
        .unwrap();
    refuses_an_unsourced("unsourcedBreak", &session);
}

#[test]
fn refuses_merging_fields_into_a_paragraph_without_them() {
    let fields = r#"<w:p w14:paraId="1A000040"><w:r><w:t xml:space="preserve">Page </w:t></w:r><w:fldSimple w:instr=" PAGE "><w:r><w:t>1</w:t></w:r></w:fldSimple><w:r><w:fldChar w:fldCharType="begin"/></w:r><w:r><w:instrText xml:space="preserve"> NUMPAGES </w:instrText></w:r><w:r><w:fldChar w:fldCharType="separate"/></w:r><w:r><w:t>2</w:t></w:r><w:r><w:fldChar w:fldCharType="end"/></w:r></w:p>"#;
    let session = open(&package(&format!("{}{fields}", body())));
    let delta = key(&session, "body", "Delta");
    session
        .merge_paragraphs("body", &delta, None, None)
        .unwrap();
    refuses_an_unsourced("unsourcedField", &session);
}

#[test]
fn typing_after_an_untouched_table_keeps_the_table() {
    let source = package(&body().replacen(
        "Gamma bold</w:t></w:r></w:p>",
        &format!("Gamma bold</w:t></w:r></w:p>{TWO_CELL_TABLE}"),
        1,
    ));
    let session = open(&source);
    let epsilon = key(&session, "body", "Epsilon");
    session
        .insert_text("body", &epsilon, 9, "typed ", None, None)
        .unwrap();
    let xml = document_xml(&save(&session).bytes);

    assert!(xml.contains(&format!("{TWO_CELL_TABLE}<w:p")));
    assert!(xml.contains("Epsilon typed plain"));
    assert_eq!(xml.replacen("typed ", "", 1), document_xml(&source));
}

#[test]
fn refuses_typing_beside_a_shape_after_an_untouched_table() {
    let session = open(&package(&body_with_table()));
    let beta = key(&session, "body", "Beta");
    session
        .insert_text("body", &beta, 5, " still", None, None)
        .unwrap();
    assert!(matches!(
        refusal(&session),
        Unsupported::Paragraph { ref kind, .. } if kind == "shape"
    ));
}

#[test]
fn splitting_the_paragraph_after_a_table_keeps_the_table_before_both_halves() {
    let session = open(&package(&body().replacen(
        "Gamma bold</w:t></w:r></w:p>",
        &format!("Gamma bold</w:t></w:r></w:p>{TWO_CELL_TABLE}"),
        1,
    )));
    let epsilon = key(&session, "body", "Epsilon");
    session
        .split_paragraph("body", &epsilon, 9, None, None)
        .unwrap();
    let xml = document_xml(&save(&session).bytes);

    let table = xml.find(TWO_CELL_TABLE).unwrap();
    let (first, second) = (xml.find("Epsilon").unwrap(), xml.find("plain").unwrap());
    assert!(table < first && first < second, "{xml}");
}

#[test]
fn typing_after_an_untouched_content_control_keeps_it() {
    let control = r#"<w:sdt><w:sdtPr><w:id w:val="5"/></w:sdtPr><w:sdtContent><w:p w14:paraId="1A000020"><w:r><w:t>Inside control</w:t></w:r></w:p></w:sdtContent></w:sdt>"#;
    let source = package(&body().replacen(
        "Gamma bold</w:t></w:r></w:p>",
        &format!("Gamma bold</w:t></w:r></w:p>{control}"),
        1,
    ));
    let session = open(&source);
    let epsilon = key(&session, "body", "Epsilon");
    session
        .insert_text("body", &epsilon, 9, "typed ", None, None)
        .unwrap();
    let xml = document_xml(&save(&session).bytes);

    assert!(xml.contains(&format!("{control}<w:p")));
    assert_eq!(xml.replacen("typed ", "", 1), document_xml(&source));
}

#[test]
fn typing_after_a_body_level_bookmark_keeps_it() {
    let marker = r#"<w:bookmarkStart w:id="9" w:name="mark"/><w:bookmarkEnd w:id="9"/>"#;
    let source = package(&body().replacen(
        "Gamma bold</w:t></w:r></w:p>",
        &format!("Gamma bold</w:t></w:r></w:p>{marker}"),
        1,
    ));
    let session = open(&source);
    let epsilon = key(&session, "body", "Epsilon");
    session
        .insert_text("body", &epsilon, 8, "typed ", None, None)
        .unwrap();
    let xml = document_xml(&save(&session).bytes);

    assert!(xml.contains(&format!("{marker}<w:p")));
    assert_eq!(xml.replacen("typed ", "", 1), document_xml(&source));
}
