use std::collections::BTreeMap;
use std::sync::Arc;

use docx_edit::projection::ProjectionFamily;
use docx_edit::save::session::{SessionSaveError, SessionSaveOptions, Unsupported};
use docx_edit::session::{EditSessionCore, Host};
use docx_edit::{EditCtx, EditingDoc, FormatPolicy, ListKind, Position, StoryRange, seed_from_docx};
use serde_json::Value;
use yrs::types::text::YChange;
use yrs::{Any, Map, Out, ReadTxn, Text, TextRef, Transact};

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

    let saved = match session.save_docx(&SessionSaveOptions::default()) {
        Err(SessionSaveError::Unsupported(_)) => return,
        result => result.unwrap(),
    };
    let xml = document_xml(&saved.bytes);
    let (cell, _) = xml.split_once("</w:tc>").expect("missing table cell");
    let (_, cell) = cell.split_once("<w:tc").expect("missing table cell");
    let paragraph_count = cell
        .split('<')
        .filter_map(|tag| tag.strip_prefix("w:p"))
        .filter(|tail| tail.starts_with([' ', '\t', '\r', '\n', '>', '/']))
        .count();
    assert_eq!(paragraph_count, 2, "{xml}");
    assert_eq!(cell.matches("Cell text").count(), 1, "{xml}");
}

#[test]
fn delete_equation_keeps_entity() {
    let equation = paragraph("10000001", "<m:oMath><m:r><m:t>x=1</m:t></m:r></m:oMath>");
    let untouched = paragraph("10000002", &run("&#x41;"));
    let doc = open(&package(&format!("{equation}{untouched}"), false, &[]));
    remove_first_body_paragraph(&doc);

    let saved = match doc.save_docx() {
        Err(SessionSaveError::Unsupported(_)) => return,
        result => result.unwrap(),
    };
    let xml = document_xml(&saved.bytes);
    assert!(!xml.contains("<m:oMath"), "{xml}");
    assert!(xml.contains("<w:t>&#x41;</w:t>"), "{xml}");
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

    let saved = match doc.save_docx() {
        Err(SessionSaveError::Unsupported(_)) => return,
        result => result.unwrap(),
    };
    let xml = document_xml(&saved.bytes);
    assert!(!xml.contains("Removed"), "{xml}");
    assert!(xml.contains("Bookmark end"), "{xml}");
    assert!(xml.contains(&untouched), "{xml}");
}

#[test]
fn retarget_footnote_keeps_run_properties() {
    let doc = open(&notes_package(
        r#"<w:r><w:rPr><w:vertAlign w:val="superscript"/></w:rPr><w:footnoteReference w:id="1"/></w:r>"#,
    ));
    {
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
        reference.insert(&mut txn, "footnoteRefId", Any::Number(2.0));
    }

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

    let saved = match doc.save_docx() {
        Err(SessionSaveError::Unsupported(_)) => return,
        result => result.unwrap(),
    };
    let xml = document_xml(&saved.bytes);
    assert_eq!(xml.matches("<w:fldSimple").count(), 1, "{xml}");
    assert!(xml.contains(r#"w:instr="NUMPAGES""#), "{xml}");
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

    let saved = match doc.save_docx() {
        Err(SessionSaveError::Unsupported(_)) => return,
        result => result.unwrap(),
    };
    let xml = document_xml(&saved.bytes);
    assert!(!xml.contains("Removed section text"), "{xml}");
    assert!(xml.contains("Second section text"), "{xml}");
    assert_eq!(xml.matches("<w:sectPr").count(), 2, "{xml}");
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
fn stamp_with_source_review_markup() {
    let comments = format!(
        r#"<w:comments {NS}><w:comment w:id="1" w:author="Reviewer">{}</w:comment></w:comments>"#,
        paragraph("10000011", &run("Source comment")),
    );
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
