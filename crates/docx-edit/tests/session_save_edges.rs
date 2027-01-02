use std::collections::BTreeMap;
use std::sync::Arc;

use docx_edit::projection::ProjectionFamily;
use docx_edit::save::session::{SessionSaveError, SessionSaveOptions, Unsupported};
use docx_edit::session::{EditSessionCore, Host};
use docx_edit::{
    EditCtx, EditHistory, EditOperation, EditRequest, EditSource, EditStep, EditingDoc,
    FormatPolicy, ListKind, MergeDirection, ParaAttrDelta, ParaSelector, Position, RawOp,
    SimpleFormat, StoryRange, TabStop, UndoSession, seed_from_docx,
};
use docx_parse::{S13SourceParagraph, S13SourceParagraphs};
use serde_json::Value;
use sha2::{Digest, Sha256};
use yrs::types::text::YChange;
use yrs::{Any, Assoc, Map, Out, ReadTxn, Text, TextRef, Transact};

#[path = "session_save_edges/locked_contents.rs"]
mod locked_contents;
#[path = "session_save_edges/open_fields.rs"]
mod open_fields;
#[path = "session_save_edges/xml_text.rs"]
mod xml_text;

const NS: &str = concat!(
    r#"xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main" "#,
    r#"xmlns:w14="http://schemas.microsoft.com/office/word/2010/wordml" "#,
    r#"xmlns:w15="http://schemas.microsoft.com/office/word/2012/wordml" "#,
    r#"xmlns:mc="http://schemas.openxmlformats.org/markup-compatibility/2006" "#,
    r#"xmlns:m="http://schemas.openxmlformats.org/officeDocument/2006/math" "#,
    r#"mc:Ignorable="w14 w15""#
);
const RELS: &str = "http://schemas.openxmlformats.org/package/2006/relationships";
const OFFICE_RELS: &str = "http://schemas.openxmlformats.org/officeDocument/2006/relationships";
const CONTENT_TYPE: &str = "application/vnd.openxmlformats-officedocument.wordprocessingml";
const DOCUMENT: &str = "word/document.xml";
const CORE: &str = "docProps/core.xml";
const COMMENTS: &str = "word/comments.xml";
const CORE_NS: &str = "http://schemas.openxmlformats.org/package/2006/metadata/core-properties";
const DCTERMS_NS: &str = "http://purl.org/dc/terms/";
const XSI_NS: &str = "http://www.w3.org/2001/XMLSchema-instance";

fn paragraph(id: &str, content: &str) -> String {
    format!(r#"<w:p w14:paraId="{id}">{content}</w:p>"#)
}

fn run(text: &str) -> String {
    format!("<w:r><w:t>{text}</w:t></w:r>")
}

fn package(body: &str, with_core: bool, related: &[(&str, &str, &str)]) -> Vec<u8> {
    let mut overrides = format!(
        r#"<Override PartName="/{DOCUMENT}" ContentType="{CONTENT_TYPE}.document.main+xml"/>"#
    );
    let mut root_rels = format!(
        r#"<Relationship Id="rId1" Type="{OFFICE_RELS}/officeDocument" Target="{DOCUMENT}"/>"#
    );
    let mut document_rels = String::new();
    let mut parts = vec![(
        DOCUMENT.to_owned(),
        format!(r#"<w:document {NS}><w:body>{body}</w:body></w:document>"#).into_bytes(),
    )];
    if with_core {
        overrides.push_str(
            r#"<Override PartName="/docProps/core.xml" ContentType="application/vnd.openxmlformats-package.core-properties+xml"/>"#,
        );
        root_rels.push_str(&format!(
            r#"<Relationship Id="rIdCore" Type="{RELS}/metadata/core-properties" Target="{CORE}"/>"#
        ));
        parts.push((
            CORE.to_owned(),
            br#"<cp:coreProperties xmlns:cp="http://schemas.openxmlformats.org/package/2006/metadata/core-properties"><cp:lastModifiedBy>Original</cp:lastModifiedBy></cp:coreProperties>"#.to_vec(),
        ));
    }
    for (index, &(name, kind, xml)) in related.iter().enumerate() {
        overrides.push_str(&format!(
            r#"<Override PartName="/word/{name}" ContentType="{CONTENT_TYPE}.{kind}+xml"/>"#
        ));
        document_rels.push_str(&format!(
            r#"<Relationship Id="rId{index}" Type="{OFFICE_RELS}/{kind}" Target="{name}"/>"#
        ));
        parts.push((format!("word/{name}"), xml.as_bytes().to_vec()));
    }
    parts.extend([
        (
            "[Content_Types].xml".to_owned(),
            format!(
                r#"<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/>{overrides}</Types>"#
            )
            .into_bytes(),
        ),
        (
            "_rels/.rels".to_owned(),
            format!(r#"<Relationships xmlns="{RELS}">{root_rels}</Relationships>"#).into_bytes(),
        ),
        (
            "word/_rels/document.xml.rels".to_owned(),
            format!(r#"<Relationships xmlns="{RELS}">{document_rels}</Relationships>"#).into_bytes(),
        ),
    ]);
    ooxml_opc::rezip_parts(&parts).unwrap()
}

fn open(bytes: &[u8]) -> EditingDoc {
    let doc = EditingDoc::new(7);
    seed_from_docx(&doc, bytes).unwrap();
    doc
}

fn parts(bytes: &[u8]) -> BTreeMap<String, Vec<u8>> {
    ooxml_opc::unzip_parts(bytes).unwrap().into_iter().collect()
}

fn document_xml(bytes: &[u8]) -> String {
    String::from_utf8(parts(bytes).remove(DOCUMENT).unwrap()).unwrap()
}

fn replace_part(source: &[u8], part: &str, xml: String) -> Vec<u8> {
    let mut parts = parts(source);
    *parts.get_mut(part).unwrap() = xml.into_bytes();
    ooxml_opc::rezip_parts(&parts.into_iter().collect::<Vec<_>>()).unwrap()
}

fn remove_first_body_paragraph(doc: &EditingDoc) {
    let first = &doc.paragraphs("body").unwrap()[0].para_id;
    let end = doc.paragraph_mark_position(first).unwrap().index + 1;
    let mut txn = doc.yrs_doc().transact_mut();
    let body: TextRef = txn
        .get_map("stories")
        .and_then(|stories| stories.get(&txn, "body"))
        .unwrap()
        .cast()
        .unwrap();
    body.remove_range(&mut txn, 0, end);
}

/// Takes the last unit out of `story`, as an app that edits the shared document can.
fn remove_last_unit(doc: &EditingDoc, story: &str) {
    let mut txn = doc.yrs_doc().transact_mut();
    let text: TextRef = txn
        .get_map("stories")
        .and_then(|stories| stories.get(&txn, story))
        .unwrap()
        .cast()
        .unwrap();
    let last = text.len(&txn) - 1;
    text.remove_range(&mut txn, last, 1);
}

fn notes_package(references: &str) -> Vec<u8> {
    let notes = format!(
        r#"<w:footnotes {NS}><w:footnote w:id="1">{}</w:footnote><w:footnote w:id="2">{}</w:footnote></w:footnotes>"#,
        paragraph("10000011", &run("First note")),
        paragraph("10000012", &run("Second note")),
    );
    package(
        &paragraph("10000001", references),
        false,
        &[("footnotes.xml", "footnotes", &notes)],
    )
}

fn stamp_options() -> SessionSaveOptions {
    SessionSaveOptions {
        modified_by: Some("Ada".to_owned()),
        ..SessionSaveOptions::default()
    }
}

#[test]
fn a_page_break_that_ends_a_cover_page_is_all_that_its_save_takes_out() {
    const BREAK: &str = r#"<w:r><w:br w:type="page"/></w:r>"#;
    for before in [String::new(), run("Date")] {
        for first in ["", BREAK] {
            let lines = [
                paragraph("10000001", &format!("{}{first}", run("Title"))),
                paragraph("10000002", &run("Author")),
                paragraph("10000003", &format!("{before}{BREAK}")),
            ];
            let control = format!(
                r#"<w:sdt><w:sdtPr><w:id w:val="5"/><w:docPartObj><w:docPartGallery w:val="Cover Pages"/><w:docPartUnique/></w:docPartObj></w:sdtPr><w:sdtContent>{}</w:sdtContent></w:sdt>"#,
                lines.concat()
            );
            let body = format!("{control}{}", paragraph("10000004", &run("Next")));
            let doc = open(&package(&body, true, &[]));
            remove_last_unit(&doc, "body:sdt0");

            let plan = doc.paragraph_save_plan();
            let [part] = plan.spliced_parts.as_slice() else {
                panic!("the document is written whole");
            };
            let told = part.breaks.as_ref().map(|told| told.lines.as_slice());
            assert_eq!(told, Some([(2, vec![0], Vec::new())].as_slice()));
            assert!(part.changed.is_empty() && part.removed.is_empty() && part.inserted.is_empty());
        }
    }
}

/// It is the only edit, and no line is written anew for it.
#[test]
fn a_page_break_deleted_from_a_control_is_never_left_in_the_file() {
    const BREAK: &str = r#"<w:r><w:br w:type="page"/></w:r>"#;
    let lines = [
        paragraph("10000002", &format!("{}{BREAK}", run("abc"))),
        paragraph("10000003", &run("def")),
    ];
    let control = format!(
        "<w:sdt><w:sdtPr/><w:sdtContent>{}</w:sdtContent></w:sdt>",
        lines.concat()
    );
    let first = paragraph("10000001", &run("a"));
    let doc = open(&package(&format!("{first}{control}"), true, &[]));
    doc.delete_range(&EditCtx::local("", ""), StoryRange::new("body:sdt0", 4, 5))
        .unwrap();
    let plan = doc.paragraph_save_plan();
    assert_eq!(plan.touched_parts.len(), 1);
    match doc.save_docx() {
        Ok(saved) => assert!(!document_xml(&saved.bytes).contains("<w:br")),
        Err(error) => assert!(matches!(error, SessionSaveError::Unsupported(_))),
    }
}

#[test]
fn saves_an_edit_without_options() {
    let source = package(&paragraph("10000001", &run("Body")), true, &[]);
    let doc = open(&source);
    doc.insert_text(
        &EditCtx::local("", ""),
        Position::new("body", 0),
        "Edited ",
        FormatPolicy::Inherit,
    )
    .unwrap();

    let saved = doc.save_docx().unwrap();
    assert_eq!(saved.report.changed_parts, [DOCUMENT]);
    let reopened = open(&saved.bytes);
    assert_eq!(reopened.paragraphs("body").unwrap()[0].text, "Edited Body");
    assert_eq!(parts(&saved.bytes)[CORE], parts(&source)[CORE]);
}

#[test]
fn saves_an_edit_in_a_body_paragraph_with_a_positional_tab_run() {
    let tab = r#"<w:r><w:ptab w:relativeTo="margin" w:alignment="right" w:leader="none"/></w:r>"#;
    let line = format!("{}{tab}{}", run("LEFT"), run("RIGHT"));
    let doc = open(&package(&paragraph("10000001", &line), false, &[]));
    doc.insert_text(
        &EditCtx::local("", ""),
        Position::new("body", 0),
        "X",
        FormatPolicy::Inherit,
    )
    .unwrap();

    let saved = doc.save_docx().unwrap();
    let reopened = open(&saved.bytes);
    assert_eq!(reopened.paragraphs("body").unwrap()[0].text, "XLEFTRIGHT");
}

#[test]
fn saves_an_edit_beside_a_symbol_and_a_missing_comment() {
    let first = paragraph("10000001", &run("Body"));
    for id in ["7", "07"] {
        let untouched = paragraph(
            "10000002",
            &format!(
                r#"<w:commentRangeStart w:id="{id}"/><w:r><w:sym w:char="0009"/></w:r><w:commentRangeEnd w:id="{id}"/><w:r><w:commentReference w:id="{id}"/></w:r>"#
            ),
        );
        let doc = open(&package(&format!("{first}{untouched}"), false, &[]));
        doc.insert_text(
            &EditCtx::local("", ""),
            Position::new("body", 0),
            "Edited ",
            FormatPolicy::Inherit,
        )
        .unwrap();

        let xml = document_xml(&doc.save_docx().unwrap().bytes);
        assert!(xml.contains("Edited"), "{xml}");
        assert!(xml.contains(&untouched), "{xml}");
    }
}

#[test]
fn refuses_save_without_source() {
    assert!(matches!(
        EditingDoc::new(7).save_docx(),
        Err(SessionSaveError::NoSource)
    ));
}

#[test]
fn refuses_a_created_list_definition() {
    let doc = open(&package(&paragraph("10000001", &run("Body")), false, &[]));
    let key = &doc.paragraphs("body").unwrap()[0].para_id;
    doc.ensure_list_definition(&EditCtx::local("", ""), "body", key, ListKind::Bullet)
        .unwrap();

    assert!(matches!(
        doc.save_docx(),
        Err(SessionSaveError::Unsupported(Unsupported::CreatedLists))
    ));
}

#[test]
fn refuses_a_style_language_edit() {
    let doc = open(&package(&paragraph("10000001", &run("Body")), false, &[]));
    assert!(
        doc.set_style_language(&EditCtx::local("", ""), None, r#"{"lang":"fr-FR"}"#)
            .unwrap()
    );

    assert!(matches!(
        doc.save_docx(),
        Err(SessionSaveError::Unsupported(Unsupported::StyleLanguages))
    ));
}

#[test]
fn refuses_a_whole_body_write() {
    let doc = open(&package(&paragraph("10000001", &run("Body")), false, &[]));
    doc.insert_table(&EditCtx::local("", ""), Position::new("body", 0), 1, 1)
        .unwrap();

    assert!(matches!(
        doc.save_docx(),
        Err(SessionSaveError::Unsupported(Unsupported::WholePart { part })) if part == DOCUMENT
    ));
}

#[test]
fn refuses_a_story_with_revision_ranges() {
    let plain = paragraph("10000001", &run("Body"));
    let tracked = paragraph(
        "10000002",
        concat!(
            r#"<w:moveFromRangeStart w:id="1" w:name="move"/>"#,
            "<w:r><w:t>Moved text</w:t></w:r>",
            r#"<w:moveFromRangeEnd w:id="1"/>"#,
        ),
    );
    let doc = open(&package(&format!("{plain}{tracked}"), false, &[]));
    doc.insert_text(
        &EditCtx::local("", ""),
        Position::new("body", 0),
        "Edited ",
        FormatPolicy::Inherit,
    )
    .unwrap();

    assert!(matches!(
        doc.save_docx(),
        Err(SessionSaveError::Unsupported(Unsupported::Story {
            family: ProjectionFamily::Markers,
            kind,
        })) if kind == "revisions"
    ));
}

#[test]
fn split_final_table_cell() {
    let table = r#"<w:tbl><w:tblGrid><w:gridCol w:w="4000"/></w:tblGrid><w:tr><w:tc><w:tcPr><w:tcW w:w="4000" w:type="dxa"/></w:tcPr><w:p w14:paraId="10000002"><w:r><w:t>Cell text</w:t></w:r></w:p></w:tc></w:tr></w:tbl>"#;
    let body = format!("{}{table}", paragraph("10000001", &run("Before table")));
    let host = Host::new(Arc::new(|| 0), Arc::new(|| 7), Arc::new(|| 0.0));
    let session = EditSessionCore::new(7, host);
    session
        .seed_from_docx(&package(&body, false, &[]), None)
        .unwrap();
    let cell = "body:t0:r0c0";
    let paragraphs: Value = serde_json::from_str(&session.paragraphs(cell).unwrap()).unwrap();
    let key = paragraphs[0]["paraId"].as_str().unwrap();
    session.split_paragraph(cell, key, 9, None, None).unwrap();
    let paragraphs: Value = serde_json::from_str(&session.paragraphs(cell).unwrap()).unwrap();
    assert_eq!(paragraphs.as_array().unwrap().len(), 2);

    assert!(matches!(
        session.save_docx(&SessionSaveOptions::default()),
        Err(SessionSaveError::Unsupported(Unsupported::NestedParagraph))
    ));
}

#[test]
fn delete_equation_keeps_entity() {
    let equation = paragraph("10000001", "<m:oMath><m:r><m:t>x=1</m:t></m:r></m:oMath>");
    let untouched = paragraph("10000002", &run("&#x41;"));
    let doc = open(&package(&format!("{equation}{untouched}"), false, &[]));
    remove_first_body_paragraph(&doc);

    let xml = document_xml(&doc.save_docx().unwrap().bytes);
    assert!(xml.contains(&untouched), "{xml}");
    assert!(!xml.contains("oMath"), "{xml}");
}

#[test]
fn delete_citation_data_refuses_a_whole_write() {
    let begin = r#"<w:fldChar w:fldCharType="begin"><w:fldData xml:space="preserve">QQ==</w:fldData></w:fldChar>"#;
    let citation = [
        begin,
        "<w:instrText> ADDIN EN.CITE </w:instrText>",
        r#"<w:fldChar w:fldCharType="separate"/>"#,
        "<w:t>(1)</w:t>",
        r#"<w:fldChar w:fldCharType="end"/>"#,
    ];
    let citation = citation.map(|held| format!("<w:r>{held}</w:r>")).concat();
    let citation = paragraph("10000001", &citation);
    let untouched = paragraph("10000002", &run("&#x41;"));
    let doc = open(&package(&format!("{citation}{untouched}"), false, &[]));
    remove_first_body_paragraph(&doc);

    assert!(matches!(
        doc.save_docx(),
        Err(SessionSaveError::Unsupported(Unsupported::WholePart { part })) if part == DOCUMENT
    ));
}

#[test]
fn delete_bookmark_start_keeps_collapsed() {
    delete_bookmark_start_keeps_untouched(
        "<w:pPr><w15:collapsed/></w:pPr><w:r><w:t>Untouched</w:t></w:r>",
    );
}

#[test]
fn delete_bookmark_start_keeps_alternate_content() {
    delete_bookmark_start_keeps_untouched(concat!(
        "<w:pPr><mc:AlternateContent>",
        r#"<mc:Choice Requires="w15"><w:keepNext/></mc:Choice>"#,
        "<mc:Fallback><w:keepLines/></mc:Fallback>",
        "</mc:AlternateContent></w:pPr><w:r><w:t>Untouched</w:t></w:r>",
    ));
}

fn delete_bookmark_start_keeps_untouched(content: &str) {
    let first = paragraph(
        "10000001",
        r#"<w:bookmarkStart w:id="1" w:name="CrossParagraph"/><w:r><w:t>Removed</w:t></w:r>"#,
    );
    let second = paragraph(
        "10000002",
        r#"<w:r><w:t>Bookmark end</w:t></w:r><w:bookmarkEnd w:id="1"/>"#,
    );
    let untouched = paragraph("10000003", content);
    let doc = open(&package(&format!("{first}{second}{untouched}"), false, &[]));
    remove_first_body_paragraph(&doc);

    assert!(matches!(
        doc.save_docx(),
        Err(SessionSaveError::Unsupported(Unsupported::WholePart { part })) if part == DOCUMENT
    ));
}

#[test]
fn retarget_footnote_keeps_run_properties() {
    let doc = open(&notes_package(
        r#"<w:r><w:rPr><w:vertAlign w:val="superscript"/></w:rPr><w:footnoteReference w:id="1"/></w:r>"#,
    ));
    retarget_footnote(&doc, 2.0);

    let xml = document_xml(&doc.save_docx().unwrap().bytes);
    assert_eq!(xml.matches("<w:footnoteReference").count(), 1, "{xml}");
    let reference_run = xml
        .split("</w:r>")
        .find(|run| run.contains("<w:footnoteReference"))
        .unwrap();
    assert!(
        reference_run.contains(r#"<w:footnoteReference w:id="2""#),
        "{xml}"
    );
    assert!(
        reference_run.contains(r#"<w:rPr><w:vertAlign w:val="superscript"/></w:rPr>"#),
        "{xml}"
    );
}

fn retarget_footnote(doc: &EditingDoc, target: f64) {
    let mut txn = doc.yrs_doc().transact_mut();
    let body: TextRef = txn
        .get_map("stories")
        .and_then(|stories| stories.get(&txn, "body"))
        .unwrap()
        .cast()
        .unwrap();
    let reference = body
        .diff(&txn, YChange::identity)
        .into_iter()
        .find_map(|chunk| match chunk.insert {
            Out::YMap(map) if map.get(&txn, "footnoteRefId").is_some() => Some(map),
            _ => None,
        })
        .expect("seeded footnote reference");
    reference.insert(&mut txn, "footnoteRefId", Any::Number(target));
}

#[test]
fn delete_first_adjacent_footnote_reference() {
    let doc = open(&notes_package(concat!(
        r#"<w:r><w:footnoteReference w:id="1"/></w:r>"#,
        r#"<w:r><w:footnoteReference w:id="2"/></w:r>"#,
    )));
    doc.delete_range(&EditCtx::local("", ""), StoryRange::new("body", 0, 1))
        .unwrap();

    let xml = document_xml(&doc.save_docx().unwrap().bytes);
    assert_eq!(xml.matches("<w:footnoteReference").count(), 1, "{xml}");
    assert!(xml.contains(r#"<w:footnoteReference w:id="2""#), "{xml}");
}

#[test]
fn delete_first_adjacent_field() {
    let fields = concat!(
        r#"<w:fldSimple w:instr="PAGE"><w:r><w:t>1</w:t></w:r></w:fldSimple>"#,
        r#"<w:fldSimple w:instr="NUMPAGES"><w:r><w:t>2</w:t></w:r></w:fldSimple>"#,
    );
    let doc = open(&package(&paragraph("10000001", fields), false, &[]));
    doc.delete_range(&EditCtx::local("", ""), StoryRange::new("body", 0, 1))
        .unwrap();

    let xml = document_xml(&doc.save_docx().unwrap().bytes);
    assert_eq!(xml.matches("<w:fldSimple").count(), 1, "{xml}");
    assert!(xml.contains(r#"w:instr="NUMPAGES""#), "{xml}");
}

#[test]
fn insert_at_single_run_field_edge_never_drops_the_result() {
    let page = concat!(
        r#"<w:r><w:fldChar w:fldCharType="begin"/><w:instrText>PAGE</w:instrText>"#,
        r#"<w:fldChar w:fldCharType="separate"/><w:t>1</w:t><w:fldChar w:fldCharType="end"/></w:r>"#,
    );
    let index = concat!(
        r#"<w:r><w:fldChar w:fldCharType="begin"/><w:instrText>XE "Entry"</w:instrText>"#,
        r#"<w:fldChar w:fldCharType="end"/></w:r>"#,
    );
    for (field, separators) in [(page, 1), (index, 0)] {
        let body = paragraph("10000001", &format!("{}{field}", run("Page ")));
        let doc = open(&package(&body, false, &[]));
        doc.insert_text(
            &EditCtx::local("", ""),
            Position::new("body", 5),
            "number ",
            FormatPolicy::Inherit,
        )
        .unwrap();

        let saved = match doc.save_docx() {
            Ok(saved) => saved,
            Err(SessionSaveError::Unsupported(Unsupported::WholePart { part })) => {
                assert_eq!(part, "word/document.xml");
                continue;
            }
            Err(error) => panic!("{error:?}"),
        };
        let xml = document_xml(&saved.bytes);
        assert!(xml.contains(field), "{xml}");
        assert!(xml.contains("number "), "{xml}");
        assert_eq!(
            xml.matches(r#"w:fldCharType="separate""#).count(),
            separators,
            "{xml}"
        );
    }
}

#[test]
fn refuses_bold_on_simple_field() {
    let field = r#"<w:fldSimple w:instr="PAGE"><w:r><w:t>1</w:t></w:r></w:fldSimple>"#;
    let doc = open(&package(&paragraph("10000001", field), false, &[]));
    doc.toggle_format(
        &EditCtx::local("", ""),
        StoryRange::new("body", 0, 1),
        SimpleFormat::Bold,
    )
    .unwrap();

    assert!(matches!(
        doc.save_docx(),
        Err(SessionSaveError::Unsupported(Unsupported::Paragraph {
            family: ProjectionFamily::Fields, kind, paragraph: 0,
        })) if kind == "unsourcedField"
    ));
}

#[test]
fn refuses_bold_on_retained_footnote_reference() {
    let doc = open(&notes_package(concat!(
        r#"<w:r><w:footnoteReference w:id="1"/></w:r>"#,
        r#"<w:r><w:footnoteReference w:id="2"/></w:r>"#,
    )));
    let ctx = EditCtx::local("", "");
    let range = StoryRange::new("body", 0, 1);
    doc.delete_range(&ctx, range.clone()).unwrap();
    doc.toggle_format(&ctx, range, SimpleFormat::Bold).unwrap();

    assert!(matches!(
        doc.save_docx(),
        Err(SessionSaveError::Unsupported(Unsupported::Paragraph {
            family: ProjectionFamily::Fields, kind, paragraph: 0,
        })) if kind == "unsourcedNoteRef"
    ));
}

#[test]
fn refuses_fractional_footnote_id() {
    let doc = open(&notes_package(
        r#"<w:r><w:footnoteReference w:id="1"/></w:r>"#,
    ));
    retarget_footnote(&doc, 2.5);

    assert!(matches!(
        doc.save_docx(),
        Err(SessionSaveError::Unsupported(Unsupported::Paragraph {
            family: ProjectionFamily::Fields, kind, paragraph: 0,
        })) if kind == "unsourcedNoteRef"
    ));
}

fn source_comments(id: &str) -> String {
    format!(
        r#"<w:comments {NS}><w:comment w:id="{id}" w:author="Reviewer">{}</w:comment></w:comments>"#,
        paragraph("10000011", &run("Source comment")),
    )
}

#[test]
fn refuses_deleting_the_only_reference_to_an_empty_range_in_an_untouched_cell() {
    for id in ["1", "1e3", "9007199254740993"] {
        let first = paragraph(
            "10000001",
            &format!(r#"<w:r><w:t>Removed</w:t><w:commentReference w:id="{id}"/></w:r>"#),
        );
        let kept = paragraph("10000002", &run("Keep"));
        let cell = paragraph(
            "10000003",
            &format!(r#"<w:commentRangeStart w:id="{id}"/><w:commentRangeEnd w:id="{id}"/>"#),
        );
        let body = format!(
            r#"{first}{kept}<w:tbl><w:tblGrid><w:gridCol w:w="4000"/></w:tblGrid><w:tr><w:tc>{cell}</w:tc></w:tr></w:tbl>"#
        );
        let doc = open(&package(
            &body,
            false,
            &[("comments.xml", "comments", &source_comments(id))],
        ));
        remove_first_body_paragraph(&doc);

        assert_eq!(
            doc.save_docx().unwrap_err().to_string(),
            "the native session save does not write a whole write of word/document.xml",
            "{id}"
        );
    }
}

#[test]
fn refuses_removing_a_source_comment() {
    let body = paragraph(
        "10000001",
        r#"<w:commentRangeStart w:id="1"/><w:r><w:t>Body</w:t></w:r><w:commentRangeEnd w:id="1"/><w:r><w:commentReference w:id="1"/></w:r>"#,
    );
    let doc = open(&package(
        &body,
        false,
        &[("comments.xml", "comments", &source_comments("1"))],
    ));
    doc.apply_raw_ops(
        "body",
        vec![RawOp::RemoveComment { id: "1".to_owned() }],
        &EditCtx::local("", ""),
    )
    .unwrap();

    assert!(matches!(
        doc.save_docx(),
        Err(SessionSaveError::Unsupported(Unsupported::Comments))
    ));
}

#[test]
fn refuses_created_story() {
    let doc = open(&package(&paragraph("10000001", &run("Body")), false, &[]));
    doc.create_story("hf:new", "Header", "Normal", "left")
        .unwrap();

    assert!(matches!(
        doc.save_docx(),
        Err(SessionSaveError::Unsupported(Unsupported::Story { family: ProjectionFamily::StoriesAux, kind }))
            if kind == "hf:new"
    ));
}

#[test]
fn refuses_authored_raw_mark() {
    let doc = open(&package(&paragraph("10000001", &run("Body")), false, &[]));
    doc.apply_raw_ops(
        "body",
        vec![RawOp::SetRawMark {
            id: "body#0".to_owned(),
            at: 1,
            assoc: Assoc::After,
            ordinal: 0,
            xml: r#"<w:proofErr w:type="spellStart"/>"#.to_owned(),
        }],
        &EditCtx::local("", ""),
    )
    .unwrap();

    assert!(matches!(
        doc.save_docx(),
        Err(SessionSaveError::Unsupported(Unsupported::PackageMetadata))
    ));
}

#[test]
fn refuses_adding_tab_stop_to_existing_paragraph_properties() {
    let body = paragraph(
        "10000001",
        "<w:pPr><w:keepNext/></w:pPr><w:r><w:t>Body</w:t></w:r>",
    );
    let doc = open(&package(&body, false, &[]));
    let key = doc.paragraphs("body").unwrap()[0].para_id.clone();
    doc.add_tab_stop(
        &EditCtx::local("", ""),
        &ParaSelector::One(key),
        &TabStop {
            pos: 720.0,
            alignment: "left".to_owned(),
            leader: None,
        },
    )
    .unwrap();

    assert!(matches!(
        doc.save_docx(),
        Err(SessionSaveError::Unsupported(Unsupported::Paragraph {
            family: ProjectionFamily::Fields, kind, paragraph: 0,
        })) if kind == "tabs"
    ));
}

#[test]
fn refuses_shading_edit_to_existing_paragraph_properties() {
    let body = paragraph(
        "10000001",
        "<w:pPr><w:keepNext/></w:pPr><w:r><w:t>Body</w:t></w:r>",
    );
    let doc = open(&package(&body, false, &[]));
    let key = doc.paragraphs("body").unwrap()[0].para_id.clone();
    let mut delta = ParaAttrDelta::default();
    delta.other.insert(
        "shading".to_owned(),
        Some(Any::from_json(r#"{"fill":{"rgb":"FFFF00"}}"#).unwrap()),
    );
    doc.set_paragraph_attrs(&EditCtx::local("", ""), &ParaSelector::One(key), &delta)
        .unwrap();

    assert!(matches!(
        doc.save_docx(),
        Err(SessionSaveError::Unsupported(Unsupported::Paragraph {
            family: ProjectionFamily::Fields, kind, paragraph: 0,
        })) if kind == "shading"
    ));
}

#[test]
fn a_restyled_paragraph_saves_without_what_its_styles_give() {
    let looks = [
        r#"<w:shd w:val="clear" w:color="auto" w:fill="EEEEEE"/>"#,
        r#"<w:pBdr><w:top w:val="single" w:sz="4" w:space="1" w:color="auto"/></w:pBdr>"#,
        r#"<w:tabs><w:tab w:val="left" w:pos="2000"/></w:tabs>"#,
    ];
    for look in looks {
        let styles = format!(
            r#"<w:styles {NS}><w:style w:type="paragraph" w:default="1" w:styleId="Body"><w:name w:val="Body"/></w:style><w:style w:type="paragraph" w:styleId="Code"><w:name w:val="Code"/><w:pPr>{look}</w:pPr></w:style></w:styles>"#
        );
        for (from, to, by_name) in [
            ("Body", "Code", true),
            ("Body", "Code", false),
            ("Code", "Body", true),
            ("Code", "Body", false),
        ] {
            let content = format!(
                r#"<w:pPr><w:pStyle w:val="{from}"/></w:pPr>{}"#,
                run("Text")
            );
            let body = paragraph("10000001", &content);
            let doc = open(&package(&body, false, &[("styles.xml", "styles", &styles)]));
            let key = doc.paragraphs("body").unwrap()[0].para_id.clone();
            if by_name {
                doc.set_paragraph_attr(&key, "pStyle", Any::from(to))
                    .unwrap();
            } else {
                let mut delta = ParaAttrDelta::default();
                delta.other.insert("pStyle".to_owned(), Some(Any::from(to)));
                doc.set_paragraph_attrs(&EditCtx::local("", ""), &ParaSelector::One(key), &delta)
                    .unwrap();
            }
            let saved = doc.save_docx();
            let saved = saved.unwrap_or_else(|error| panic!("{from} to {to}, {look}: {error:?}"));
            let xml = document_xml(&saved.bytes);
            assert!(
                xml.contains(&format!(r#"<w:pStyle w:val="{to}"/>"#)),
                "{xml}"
            );
            for tag in ["<w:shd", "<w:pBdr", "<w:tabs"] {
                assert!(!xml.contains(tag), "{xml}");
            }
        }
    }
}

#[test]
fn body_edit_with_single_quoted_header_duplicate_override_same_as_base() {
    let header = format!(
        r#"<w:hdr {NS}>{}</w:hdr>"#,
        paragraph("10000002", &run("Header"))
    );
    let body = format!(
        r#"{}<w:sectPr><w:headerReference xmlns:r="{OFFICE_RELS}" r:id="rId0" w:type="default"/></w:sectPr>"#,
        paragraph("10000001", &run("Body"))
    );
    let source = package(&body, false, &[("header1.xml", "header", &header)]);
    let path = "[Content_Types].xml";
    let types = String::from_utf8(parts(&source).remove(path).unwrap()).unwrap();
    let source = replace_part(
        &source,
        path,
        types.replace(
            r#"PartName="/word/header1.xml""#,
            "PartName='/word/header1.xml'",
        ),
    );
    let doc = open(&source);
    doc.insert_text(
        &EditCtx::local("", ""),
        Position::new("body", 0),
        "Edited ",
        FormatPolicy::Inherit,
    )
    .unwrap();

    let saved = parts(&doc.save_docx().unwrap().bytes);
    let types = std::str::from_utf8(&saved[path]).unwrap();
    assert!(types.contains("PartName='/word/header1.xml'"), "{types}");
    assert!(types.contains(r#"PartName="/word/header1.xml""#), "{types}");
    assert_eq!(saved["word/header1.xml"], header.as_bytes());
}

#[test]
fn delete_paragraph_keeps_section_break() {
    let first = paragraph(
        "10000001",
        r#"<w:pPr><w:sectPr><w:type w:val="nextPage"/><w:pgSz w:w="12240" w:h="15840"/></w:sectPr></w:pPr><w:r><w:t>Removed section text</w:t></w:r>"#,
    );
    let second = paragraph("10000002", &run("Second section text"));
    let doc = open(&package(
        &format!(r#"{first}{second}<w:sectPr><w:pgSz w:w="15840" w:h="12240"/></w:sectPr>"#),
        false,
        &[],
    ));
    remove_first_body_paragraph(&doc);

    assert!(matches!(
        doc.save_docx(),
        Err(SessionSaveError::Unsupported(Unsupported::Sections))
    ));
}

fn delete_whole(doc: &EditingDoc, para_id: &str) {
    let request = EditRequest {
        expect_version: doc.version(),
        source: EditSource::Agent,
        history: EditHistory::None,
        steps: vec![EditStep::new(EditOperation::DeleteParagraphs {
            story: "body".into(),
            first_para_id: para_id.into(),
            last_para_id: para_id.into(),
        })],
    };
    doc.apply_edits(&request, &UndoSession::new())
        .unwrap()
        .unwrap();
}

/// A line that took the mark of the one behind it, and then goes as a whole, takes what both held.
#[test]
fn deleting_two_joined_lines_in_front_of_a_section_end_leaves_that_line() {
    let hidden = r#"<w14:conflictIns w:id="5"><w:r><w:t>Hidden</w:t></w:r></w14:conflictIns>"#;
    let [first, ahead, gone] = [
        ("1", run("First")),
        ("2", run("Ahead")),
        ("3", hidden.to_owned()),
    ]
    .map(|(id, line)| paragraph(&format!("1000000{id}"), &line));
    let end = r#"<w:pPr><w:sectPr><w:pgSz w:w="12240" w:h="15840"/></w:sectPr></w:pPr>"#;
    let last = paragraph("10000004", &format!("{end}{}", run("End")));
    let rest = paragraph("10000005", &run("Rest"));
    let source = package(
        &format!("{first}{ahead}{gone}{last}{rest}<w:sectPr/>"),
        false,
        &[],
    );
    let doc = open(&source);
    doc.merge_paragraphs(&EditCtx::local("", ""), "10000002", MergeDirection::Forward)
        .unwrap();
    delete_whole(&doc, "10000002");
    let saved = doc.save_docx().unwrap();
    let expected = document_xml(&source).replace(&format!("{ahead}{gone}"), "");
    assert_eq!(document_xml(&saved.bytes), expected);
}

/// A program deletes a line in front of the one that ends a section: that one stays as the file has
/// it, whatever the other held.
#[test]
fn deleting_the_line_in_front_of_a_section_end_leaves_that_line() {
    for line in [
        String::new(),
        "<w:r><w:rPr/></w:r>".to_owned(),
        r#"<w:bookmarkStart w:id="1" w:name="b"/><w:bookmarkEnd w:id="1"/>"#.to_owned(),
        "<w:proofErr w:type=\"spellStart\"/><w:proofErr w:type=\"spellEnd\"/>".to_owned(),
        r#"<w14:conflictIns w:id="5"><w:r><w:t>Hidden</w:t></w:r></w14:conflictIns>"#.to_owned(),
        run("Words"),
    ] {
        let first = paragraph("10000001", &run("First"));
        let gone = paragraph("10000002", &line);
        let end = r#"<w:pPr><w:sectPr><w:pgSz w:w="12240" w:h="15840"/></w:sectPr></w:pPr>"#;
        let last = paragraph("10000003", &format!("{end}{}", run("End")));
        let rest = paragraph("10000004", &run("Rest"));
        let body = format!("{first}{gone}{last}{rest}<w:sectPr/>");
        let source = package(&body, false, &[]);
        let doc = open(&source);
        delete_whole(&doc, "10000002");
        let saved = doc
            .save_docx()
            .unwrap_or_else(|error| panic!("{line}: {error:?}"));
        let expected = document_xml(&source).replace(&gone, "");
        assert_eq!(document_xml(&saved.bytes), expected, "{line}");
    }
}

#[test]
fn stamp_without_core_properties() {
    let source = package(&paragraph("10000001", &run("Body")), false, &[]);
    let doc = open(&source);
    assert!(matches!(
        doc.save_docx_with_options(&stamp_options()),
        Err(SessionSaveError::Unsupported(Unsupported::PackageMetadata))
    ));
}

#[test]
fn edited_stamp_without_core_properties() {
    let doc = open(&package(&paragraph("10000001", &run("Body")), false, &[]));
    doc.insert_text(
        &EditCtx::local("", ""),
        Position::new("body", 0),
        "Edited ",
        FormatPolicy::Inherit,
    )
    .unwrap();
    assert!(matches!(
        doc.save_docx_with_options(&stamp_options()),
        Err(SessionSaveError::Unsupported(Unsupported::PackageMetadata))
    ));
}

#[test]
fn refuses_stamp_on_unsupported_core_roots() {
    let source = package(&paragraph("10000001", &run("Body")), true, &[]);
    let date = SessionSaveOptions {
        update_modified_date: true,
        ..SessionSaveOptions::default()
    };
    let author = stamp_options();
    for (core, options) in [
        (
            format!(r#"<coreProperties xmlns="{CORE_NS}"></coreProperties>"#),
            &author,
        ),
        (
            format!(r#"<cp:coreProperties xmlns:cp="{CORE_NS}"/>"#),
            &author,
        ),
        (
            format!(
                r#"<cp:coreProperties xmlns:cp="{CORE_NS}" xmlns:xsi="{XSI_NS}"></cp:coreProperties>"#
            ),
            &date,
        ),
        (
            format!(
                r#"<cp:coreProperties xmlns:cp="{CORE_NS}" xmlns:dcterms="{DCTERMS_NS}"></cp:coreProperties>"#
            ),
            &date,
        ),
    ] {
        let doc = open(&replace_part(&source, CORE, core));
        for edited in [false, true] {
            if edited {
                doc.insert_text(
                    &EditCtx::local("", ""),
                    Position::new("body", 0),
                    "Edited ",
                    FormatPolicy::Inherit,
                )
                .unwrap();
            }
            assert!(matches!(
                doc.save_docx_with_options(options),
                Err(SessionSaveError::Unsupported(Unsupported::PackageMetadata))
            ));
        }
    }
}

#[test]
fn refuses_duplicate_modified_by_stamp() {
    let source = package(&paragraph("10000001", &run("Body")), true, &[]);
    let core = format!(
        r#"<cp:coreProperties xmlns:cp="{CORE_NS}"><cp:lastModifiedBy/></cp:coreProperties>"#,
    );
    let doc = open(&replace_part(&source, CORE, core));
    assert!(matches!(
        doc.save_docx_with_options(&stamp_options()),
        Err(SessionSaveError::Unsupported(Unsupported::PackageMetadata))
    ));
}

#[test]
fn stamps_modified_date_without_body_edits() {
    let source = package(&paragraph("10000001", &run("Body")), true, &[]);
    let core = format!(
        r#"<cp:coreProperties xmlns:cp="{CORE_NS}" xmlns:dcterms="{DCTERMS_NS}" xmlns:xsi="{XSI_NS}"><cp:lastModifiedBy>Original</cp:lastModifiedBy></cp:coreProperties>"#,
    );
    let source = replace_part(&source, CORE, core);
    let options = SessionSaveOptions {
        now: "2026-01-02T03:04:05.006Z".to_owned(),
        update_modified_date: true,
        ..SessionSaveOptions::default()
    };
    let saved = open(&source).save_docx_with_options(&options).unwrap();
    assert_eq!(saved.report.changed_parts, [CORE]);
    let after = parts(&saved.bytes);
    assert_eq!(after[DOCUMENT], parts(&source)[DOCUMENT]);
    let core = std::str::from_utf8(&after[CORE]).unwrap();
    assert!(
        core.contains(r#"<dcterms:modified xsi:type="dcterms:W3CDTF">2026-01-02T03:04:05.006Z</dcterms:modified>"#),
        "{core}"
    );
}

#[test]
fn stamp_with_source_review_markup() {
    let comments = source_comments("1");
    let commented = paragraph(
        "10000001",
        r#"<w:commentRangeStart w:id="1"/><w:r><w:t>Commented text</w:t></w:r><w:commentRangeEnd w:id="1"/><w:r><w:commentReference w:id="1"/></w:r>"#,
    );
    let tracked = paragraph(
        "10000001",
        concat!(
            r#"<w:moveFromRangeStart w:id="1" w:name="move" w:author="Reviewer" w:date="2026-01-01T00:00:00Z"/>"#,
            r#"<w:moveFrom w:id="2" w:author="Reviewer" w:date="2026-01-01T00:00:00Z"><w:r><w:delText>Moved text</w:delText></w:r></w:moveFrom><w:moveFromRangeEnd w:id="1"/>"#,
            r#"<w:moveToRangeStart w:id="3" w:name="move" w:author="Reviewer" w:date="2026-01-01T00:00:00Z"/>"#,
            r#"<w:moveTo w:id="4" w:author="Reviewer" w:date="2026-01-01T00:00:00Z"><w:r><w:t>Moved text</w:t></w:r></w:moveTo><w:moveToRangeEnd w:id="3"/>"#,
        ),
    );
    let options = stamp_options();
    let cases = [
        (
            "source comment",
            package(&commented, true, &[("comments.xml", "comments", &comments)]),
        ),
        ("source tracked move", package(&tracked, true, &[])),
    ];
    let outcomes = cases.map(|(label, source)| {
        (
            label,
            parts(&source),
            open(&source).save_docx_with_options(&options),
        )
    });
    for (label, original, result) in outcomes {
        let saved = result.unwrap_or_else(|error| panic!("{label}: {error:?}"));
        let after = parts(&saved.bytes);
        assert_eq!(after.get(DOCUMENT), original.get(DOCUMENT), "{label}");
        assert_eq!(after.get(COMMENTS), original.get(COMMENTS), "{label}");
        let core = std::str::from_utf8(&after[CORE]).unwrap();
        assert!(
            core.contains("<cp:lastModifiedBy>Ada</cp:lastModifiedBy>"),
            "{label}: {core}"
        );
    }
}

#[test]
fn invalid_clock_refused_without_edits() {
    let source = package(&paragraph("10000001", &run("Body")), true, &[]);
    let doc = open(&source);
    let options = SessionSaveOptions {
        now: "bad".to_owned(),
        ..SessionSaveOptions::default()
    };
    let unedited = doc.save_docx_with_options(&options);
    doc.insert_text(
        &EditCtx::local("", ""),
        Position::new("body", 0),
        "Edited ",
        FormatPolicy::Inherit,
    )
    .unwrap();
    let edited = doc.save_docx_with_options(&options);
    match (unedited, edited) {
        (Err(SessionSaveError::Write(unedited)), Err(SessionSaveError::Write(edited))) => {
            assert_eq!(unedited, edited);
        }
        (unedited, edited) => panic!("expected matching clock errors: {unedited:?}, {edited:?}"),
    }
}

const DOCUMENT_RELS: &str = "word/_rels/document.xml.rels";
const HEADER_RELS: &str = "word/_rels/header1.xml.rels";
const SAVE_SEED: &str = "0123456789abcdef0123456789abcdef0123456789abcdef0123456789abcdef";

#[derive(Clone, Copy, Debug, PartialEq, Eq)]
enum RelationshipSave {
    Edit,
    Hyperlink,
    RequestedHeader,
    SpacedClose,
    Header,
    Latin1,
    Latin1Selective,
    Latin1HeaderComments,
    Declared(&'static str),
    BeforeRoot(&'static str),
    NulInTarget,
}

fn relationship_source(id: &str, save: RelationshipSave) -> Vec<u8> {
    use RelationshipSave::*;

    let link = format!(
        r#"<w:hyperlink xmlns:r="{OFFICE_RELS}" r:id="{id}">{}</w:hyperlink>"#,
        run("Original")
    );
    let mut body = paragraph("10000001", &run("Body")) + &paragraph("10000002", &link);
    let entry = |quote| {
        format!(
            r#"<Relationship Id={quote}{id}{quote} Type="{OFFICE_RELS}/hyperlink" Target="https://example.com/old" TargetMode="External"/>"#
        )
    };
    let mut source = if save == Header {
        body.push_str(&format!(
            r#"<w:sectPr><w:headerReference xmlns:r="{OFFICE_RELS}" r:id="rId0" w:type="default"/></w:sectPr>"#
        ));
        let header = format!(r#"<w:hdr {NS}>{}</w:hdr>"#, paragraph("10000003", &link));
        let mut source = parts(&package(
            &body,
            false,
            &[("header1.xml", "header", &header)],
        ));
        let rels = format!(
            r#"<Relationships xmlns="{RELS}">{}</Relationships>"#,
            entry('"')
        );
        source.insert(HEADER_RELS.to_owned(), rels.into_bytes());
        source
    } else if save == Latin1HeaderComments {
        let body = paragraph(
            "10000001",
            r#"<w:commentRangeStart w:id="1"/><w:r><w:t>Body</w:t></w:r><w:commentRangeEnd w:id="1"/><w:r><w:commentReference w:id="1"/></w:r>"#,
        );
        let header = format!(
            r#"<w:hdr {NS}>{}</w:hdr>"#,
            paragraph("10000003", &run("Header"))
        );
        let comments = format!(
            r#"<w:comments {NS}><w:comment w:id="1" w:author="Reviewer">{}</w:comment></w:comments>"#,
            paragraph("10000011", &run("Comment"))
        );
        parts(&package(
            &body,
            false,
            &[
                ("header1.xml", "header", &header),
                ("comments.xml", "comments", &comments),
            ],
        ))
    } else {
        parts(&package(&body, false, &[]))
    };
    let rels = std::str::from_utf8(&source[DOCUMENT_RELS]).unwrap();
    let rels = if save == Latin1HeaderComments {
        rels.replace(r#"Id="rId0""#, &format!("Id='{id}'"))
    } else {
        let link = entry(if save == Header { '\'' } else { '"' });
        rels.replace("</Relationships>", &format!("{link}</Relationships>"))
    };
    let bytes = match save {
        SpacedClose => rels
            .replace("</Relationships>", "</Relationships >")
            .into_bytes(),
        Latin1 | Latin1Selective | Latin1HeaderComments => {
            let xml = format!(r#"<?xml version="1.0" encoding="ISO-8859-1"?>{rels}"#);
            xml.chars().map(|ch| u8::try_from(ch).unwrap()).collect()
        }
        Declared(attrs) => format!(r#"<?xml version="1.0"{attrs}?>{rels}"#).into_bytes(),
        BeforeRoot(text) => format!(r#"<?xml version="1.0"?>{text}{rels}"#).into_bytes(),
        NulInTarget => {
            let rels = rels.replace("/old", "/o\0ld");
            format!(r#"<?xml version="1.0"?>{rels}"#).into_bytes()
        }
        _ => rels.into_bytes(),
    };
    source.insert(DOCUMENT_RELS.to_owned(), bytes);
    ooxml_opc::rezip_parts(&source.into_iter().collect::<Vec<_>>()).unwrap()
}

fn save_relationship(id: &str, save: RelationshipSave) -> Result<Vec<u8>, docx_parse::ParseError> {
    use RelationshipSave::*;

    let source = relationship_source(id, save);
    let doc = open(&source);
    doc.insert_text(
        &EditCtx::local("", ""),
        Position::new("body", 0),
        "Edited ",
        FormatPolicy::Inherit,
    )
    .unwrap();
    if matches!(save, Edit | Header) {
        let saved = doc.save_docx().unwrap().bytes;
        let fixed = doc
            .save_docx_with_options(&SessionSaveOptions {
                seed: Some(SAVE_SEED.to_owned()),
                ..Default::default()
            })
            .unwrap();
        assert_eq!(parts(&saved), parts(&fixed.bytes));
        let reopened = open(&saved);
        assert_eq!(reopened.paragraphs("body").unwrap()[0].text, "Edited Body");
        return Ok(fixed.bytes);
    }

    let package = doc
        .project_document(&Default::default())
        .unwrap()
        .document
        .package;
    let mut request = hyperlink_request(save == RequestedHeader);
    let body = package.document;
    if matches!(save, Hyperlink | RequestedHeader | SpacedClose) {
        request.document.content.extend(body.content);
    } else {
        request.document = docx_parse::DocumentBody {
            content: body.content,
            final_section_properties: body.final_section_properties,
            custom_root_bindings: body.custom_root_bindings,
            comments: body.comments,
            ..Default::default()
        };
    }
    request
        .relationship_entries
        .extend(package.relationship_entries);
    if save == Latin1Selective {
        request.selective = Some(docx_parse::S13SelectiveSave {
            changed_para_ids: vec!["10000001".to_owned()],
            source_paragraphs: None,
        });
    }
    docx_parse::write_docx_s13(request, &source)
}

fn assert_relationship_twin(save: RelationshipSave, id: &str, twin: &str) {
    let saved = save_relationship(id, save).unwrap();
    let mut actual = parts(&saved);
    let expected = parts(&save_relationship(twin, save).unwrap());
    let reference = format!(r#"r:id="{id}""#);
    assert!(document_xml(&saved).contains(&reference));
    let rels = if save == RelationshipSave::Header {
        let header = std::str::from_utf8(&actual["word/header1.xml"]).unwrap();
        assert!(header.contains(&reference));
        HEADER_RELS
    } else {
        DOCUMENT_RELS
    };
    let xml = std::str::from_utf8(&actual[rels]).unwrap();
    assert!(xml.contains(&format!(r#"Id="{id}""#)));
    for bytes in actual.values_mut() {
        let xml = std::str::from_utf8(bytes).unwrap();
        *bytes = xml.replace(id, twin).into_bytes();
    }
    assert_eq!(actual, expected, "{save:?} {id}");
}

#[test]
fn unicode_relationship_saves_match_ascii_twins() {
    use RelationshipSave::*;

    for save in [Edit, Hyperlink, RequestedHeader, SpacedClose, Header] {
        for ch in ['é', '中', '😀'] {
            for digits in ["", "12"] {
                let id = format!("rId{ch}{digits}");
                assert_relationship_twin(save, &id, &format!("rIdA{digits}"));
            }
        }
    }
}

#[test]
fn latin1_relationship_id_is_refused_only_when_indexed_after_rid() {
    use RelationshipSave::*;

    for save in [
        Latin1,
        Latin1HeaderComments,
        Declared(r#" encoding="ISO-8859-1""#),
    ] {
        assert!(
            matches!(
                save_relationship("rIdé", save),
                Err(docx_parse::ParseError::Canonical(message)) if message.contains("non-UTF-8")
            ),
            "{save:?}"
        );
    }
    for attrs in ["", " encoding='utf-8'", r#" encoding = "UtF8""#] {
        assert_relationship_twin(Declared(attrs), "rIdé", "rIdA");
    }
    let saved = save_relationship("rIdé", Latin1Selective).unwrap();
    assert!(document_xml(&saved).contains("Edited"));
    let original = parts(&relationship_source("rIdé", Latin1));
    assert_eq!(parts(&saved)[DOCUMENT_RELS], original[DOCUMENT_RELS]);
    save_relationship("rIdAé", Latin1).unwrap();
}

#[test]
fn known_limit_relationship_id_is_refused_when_the_part_is_not_plainly_utf8() {
    use RelationshipSave::*;

    for save in [
        BeforeRoot("\u{a0}"),
        BeforeRoot("&#32;"),
        BeforeRoot(r#"<?xml version="1.0"?>"#),
        NulInTarget,
    ] {
        assert!(
            matches!(
                save_relationship("rIdé", save),
                Err(docx_parse::ParseError::Canonical(message)) if message.contains("non-UTF-8")
            ),
            "{save:?}"
        );
        save_relationship("rIdA", save).unwrap();
    }
}

#[test]
#[should_panic(expected = "is not a char boundary")]
fn known_limit_selective_save_panics_after_comment_before_root() {
    let source = package(&paragraph("10000001", &run("Body")), false, &[]);
    let document = document_xml(&source);
    let preamble = "<!--one-->\u{a0}";
    let xml = format!("{preamble}{document}");
    let options = SessionSaveOptions {
        source_paragraphs: Some(S13SourceParagraphs {
            part_sha256: format!("{:x}", Sha256::digest(xml.as_bytes())),
            paragraphs: vec![S13SourceParagraph {
                path: vec![0, 0],
                block: 0,
            }],
        }),
        ..SessionSaveOptions::default()
    };
    let doc = open(&replace_part(&source, DOCUMENT, xml));
    doc.insert_text(
        &EditCtx::local("", ""),
        Position::new("body", 0),
        "Edited ",
        FormatPolicy::Inherit,
    )
    .unwrap();
    doc.save_docx_with_options(&options).unwrap();
}

fn hyperlink_request(with_header: bool) -> docx_parse::S13SaveRequest {
    use serde_json::json;

    let mut request = json!({
        "determinism": {
            "seed": SAVE_SEED,
            "now": "2030-01-02T03:04:05.006Z"
        },
        "document": {"content": [{
            "type": "paragraph",
            "content": [{
                "type": "hyperlink",
                "href": "https://example.com/new",
                "children": [{"type": "run", "content": [{"type": "text", "text": "New"}]}]
            }]
        }]}
    });
    if with_header {
        request["relationshipEntries"] = json!([["rId1", {
            "id": "rId1", "type": format!("{OFFICE_RELS}/header"), "target": "header1.xml"
        }]]);
        request["headerEntries"] = json!([["rId1", {
            "type": "header", "hdrFtrType": "default", "content": []
        }]]);
        request["document"]["finalSectionProperties"] = json!({
            "headerReferences": [{"type": "default", "rId": "rId1"}]
        });
    }
    serde_json::from_value(request).unwrap()
}

/// Saves a new link beside `entries`, which hold the highest number an id can have, and expects it under `id`.
fn assert_wrapped_hyperlink_save(entries: &str, id: &str, with_header: bool) {
    let source = package(&paragraph("10000001", &run("Body")), false, &[]);
    let rels = format!(r#"<Relationships xmlns="{RELS}">{entries}</Relationships>"#);
    let source = replace_part(&source, DOCUMENT_RELS, rels);
    let saved = docx_parse::write_docx_s13(hyperlink_request(with_header), &source).unwrap();
    let saved_parts = parts(&saved);
    let hyperlink = format!(
        r#"<Relationship Id="{id}" Type="{OFFICE_RELS}/hyperlink" Target="https://example.com/new" TargetMode="External"/>"#
    );
    let header = if with_header {
        let document = std::str::from_utf8(&saved_parts[DOCUMENT]).unwrap();
        assert!(document.contains(r#"<w:headerReference w:type="default" r:id="rId1"/>"#));
        format!(r#"<Relationship Id="rId1" Type="{OFFICE_RELS}/header" Target="header1.xml"/>"#)
    } else {
        String::new()
    };
    assert_eq!(
        std::str::from_utf8(&saved_parts[DOCUMENT_RELS]).unwrap(),
        format!(r#"<Relationships xmlns="{RELS}">{entries}{hyperlink}{header}</Relationships>"#)
    );
}

#[test]
fn save_passes_over_taken_ids_after_wraparound() {
    let entries = format!(
        r#"<Relationship Id="rId18446744073709551615" Type="{OFFICE_RELS}/hyperlink" Target="https://example.com/max" TargetMode="External"/>
<Relationship Id="rId0" Type="{OFFICE_RELS}/hyperlink" Target="https://example.com/zero" TargetMode="External"/>
<Relationship Id="rId1" Type="{OFFICE_RELS}/hyperlink" Target="https://example.com/one" TargetMode="External"/>"#
    );
    assert_wrapped_hyperlink_save(&entries, "rId2", false);
}

#[test]
fn save_passes_over_an_id_in_a_processing_instruction_after_wraparound() {
    let entries = format!(
        r#"<?probe <Relationship Id="rId0"/>?>
<Relationship Id="rId18446744073709551615" Type="{OFFICE_RELS}/hyperlink" Target="https://example.com/max" TargetMode="External"/>
<Relationship Id = "rId1" Type="{OFFICE_RELS}/hyperlink" Target="https://example.com/one" TargetMode="External"/>"#
    );
    assert_wrapped_hyperlink_save(&entries, "rId2", false);
}

#[test]
fn save_appends_wrapped_hyperlink_before_requested_header() {
    let entries = format!(
        r#"<Relationship Id="rId18446744073709551615" Type="{OFFICE_RELS}/hyperlink" Target="https://example.org/rId0" TargetMode="External"/>"#
    );
    assert_wrapped_hyperlink_save(&entries, "rId0", true);
}

#[test]
fn save_preserves_relationship_ids_across_quotes_and_spacing() {
    const RELS_PART: &str = "word/_rels/document.xml.rels";
    let source = package(&paragraph("10000001", &run("Body")), false, &[]);
    let limits = docx_parse::ParseLimits::default();
    for quote in ['"', '\''] {
        for eq in ["=", " = "] {
            for ids in [
                ["rIdAscii", "rId1", "rId12"],
                ["rIdé12", "rId1é2", "rId12é"],
                ["rId中12", "rId1中2", "rId12中"],
                ["rId😀12", "rId1😀2", "rId12😀"],
                ["rId18446744073709551615", "rId0", "rId1"],
                ["rId18446744073709551616", "rId&#55;", "rId8"],
            ] {
                let mut rels = format!(r#"<Relationships xmlns="{RELS}">"#);
                for (i, id) in ids.iter().enumerate() {
                    rels.push_str(&format!(
                        r#"<Relationship Id{eq}{quote}{id}{quote} Type="{OFFICE_RELS}/hyperlink" Target="https://example.com/{i}" TargetMode="External"/>"#
                    ));
                }
                rels.push_str("</Relationships>");
                let doc = open(&replace_part(&source, RELS_PART, rels));
                doc.insert_text(
                    &EditCtx::local("", ""),
                    Position::new("body", 0),
                    "Edited ",
                    FormatPolicy::Inherit,
                )
                .unwrap();
                let saved = doc.save_docx().unwrap();
                assert!(document_xml(&saved.bytes).contains("Edited Body"));
                let reopened = open(&saved.bytes);
                assert_eq!(reopened.paragraphs("body").unwrap()[0].text, "Edited Body");

                let saved_parts = parts(&saved.bytes);
                let rels = docx_parse::parse_xml(
                    &saved_parts[RELS_PART],
                    RELS_PART,
                    &mut docx_parse::ParseBudget::new(&limits),
                )
                .unwrap();
                let mut targets = BTreeMap::new();
                for rel in rels.root().unwrap().children_by_local_name("Relationship") {
                    let id = rel.attribute(None, "Id").unwrap();
                    let target = rel.attribute(None, "Target").unwrap();
                    assert!(targets.insert(id, target).is_none(), "duplicate id {id}");
                }
                for (i, id) in ids.iter().enumerate() {
                    let id = id.replace("&#55;", "7");
                    assert_eq!(targets[id.as_str()], format!("https://example.com/{i}"));
                }
            }
        }
    }
}
