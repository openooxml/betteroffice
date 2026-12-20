use std::sync::Arc;

use docx_edit::projection::ProjectionFamily;
use docx_edit::save::session::{SessionSaveError, SessionSaveOptions, Unsupported};
use docx_edit::session::{EditSessionCore, Host};
use docx_edit::{EditCtx, EditingDoc, FormatPolicy, Position, StoryRange, seed_from_docx};
use docx_parse::paragraph_patch::{DonorV1, UnitV1, result_sha256};
use docx_parse::serializer::S13SaveRequest;
use docx_parse::{S9ParseOptions, parse_docx_s9_wire, write_docx_s13, write_docx_s13_json};
use serde_json::{Value, json};

#[allow(dead_code)]
#[path = "support/structured_fixture.rs"]
mod fixture;

use fixture::{Package, para};

const ID: &str = "1A000001";
const NEXT: &str = "1A000002";
const START: &str = r#"<w:bookmarkStart w:id="9" w:name="mark"/>"#;
const END: &str = r#"<w:bookmarkEnd w:id="9"/>"#;
const BETA: &str = "<w:r><w:t>Beta</w:t></w:r>";
const GAMMA: &str = "<w:r><w:t>Gamma</w:t></w:r>";
const PTAB: &str = r#"<w:r><w:t>Beta</w:t><w:ptab w:alignment="right" w:relativeTo="margin" w:leader="none"/></w:r>"#;

fn package(content: &str) -> Vec<u8> {
    Package::new(&[para(ID, content), para(NEXT, GAMMA)].concat()).bytes()
}

fn xml(bytes: &[u8]) -> String {
    let (_, part) = ooxml_opc::unzip_parts(bytes)
        .unwrap()
        .into_iter()
        .find(|(name, _)| name == "word/document.xml")
        .unwrap();
    String::from_utf8(part).unwrap()
}

fn open(content: &str) -> EditSessionCore {
    let host = Host::new(Arc::new(|| 0), Arc::new(|| 7), Arc::new(|| 0.0));
    let session = EditSessionCore::new(7, host);
    session.seed_from_docx(&package(content), None).unwrap();
    session
}

fn save(session: &EditSessionCore) -> Result<Vec<u8>, SessionSaveError> {
    session
        .save_docx(&SessionSaveOptions::default())
        .map(|saved| saved.bytes)
}

fn prepend(session: &EditSessionCore, text: &str) {
    session
        .insert_text("body", ID, 0, text, None, None)
        .unwrap();
}

fn assert_bookmark_error(error: SessionSaveError) {
    assert!(
        matches!(
            &error,
            SessionSaveError::Unsupported(Unsupported::Paragraph {
                family: ProjectionFamily::Markers,
                kind,
                paragraph: 0,
            }) if kind == "bookmarks"
        ),
        "{error:?}"
    );
}

#[test]
fn prepending_a_raw_cdata_terminator_is_refused() {
    let session = open(&format!("{START}<w:r><w:t>>Beta</w:t></w:r>{END}"));
    prepend(&session, "]]");
    assert_bookmark_error(save(&session).unwrap_err());
}

fn assert_middle_insert_refused(content: &str, text: &str) {
    let session = open(content);
    session
        .insert_text("body", ID, 2, text, None, None)
        .unwrap();
    assert_bookmark_error(save(&session).unwrap_err());
}

#[test]
fn inserting_after_a_break_without_a_text_donor_is_refused() {
    let run = r#"<w:r w:rsidR="00001234"><w:t>A</w:t><w:br w:clear="none"/><w:t>B</w:t></w:r>"#;
    assert_middle_insert_refused(&format!("{START}{END}{run}"), "X");
}

#[test]
fn inserting_inside_a_bookmarked_run_with_a_positioned_tab_is_refused() {
    assert_middle_insert_refused(&format!("{START}{PTAB}{END}"), "X");
}

#[test]
fn a_positioned_tab_cannot_bypass_the_bookmark_scalar_check() {
    assert_middle_insert_refused(&format!("{START}{PTAB}{END}"), "\u{1}");
}

#[test]
fn inserting_at_the_end_of_bookmarked_text_is_refused() {
    for content in [format!("{START}{BETA}{END}"), format!("{START}{END}{BETA}")] {
        let session = open(&content);
        session.insert_text("body", ID, 4, "X", None, None).unwrap();
        assert_bookmark_error(save(&session).unwrap_err());
    }
}

#[test]
fn enter_at_the_end_keeps_the_bookmarked_paragraph_verbatim() {
    let content = format!("{START}{BETA}{END}");
    let session = open(&content);
    session.split_paragraph("body", ID, 4, None, None).unwrap();
    let written = xml(&save(&session).unwrap());
    let (_, after) = written.split_once(&para(ID, &content)).unwrap();
    let (inserted, _) = after.split_once(&para(NEXT, GAMMA)).unwrap();
    assert!(inserted.starts_with("<w:p"));
}

#[test]
fn inserting_a_paragraph_after_a_bookmark_keeps_the_source_paragraph() {
    let content = format!("{START}{BETA}{END}");
    let session = open(&content);
    let batch = json!({
        "expectVersion": session.version(),
        "steps": [{
            "op": "insertParagraphs",
            "target": {"story": "body", "paraId": ID},
            "at": "end",
            "paragraphs": [{"text": "Inserted"}]
        }]
    });
    let outcome = session.apply_edits_json(&batch.to_string()).unwrap();
    let result: Value = serde_json::from_str(&outcome).unwrap();
    assert_eq!(result["applied"], json!(true), "{outcome}");
    let written = xml(&save(&session).unwrap());
    let (_, after) = written.split_once(&para(ID, &content)).unwrap();
    let (inserted, _) = after.split_once(&para(NEXT, GAMMA)).unwrap();
    assert!(inserted.contains(">Inserted</w:t>"));
}

fn assert_cleared(session: &EditSessionCore, text: &str) {
    session.set_paragraph_attr(ID, "bookmarks", "[]").unwrap();
    let written = xml(&save(session).unwrap());
    assert!(!written.contains("bookmark"));
    assert!(written.contains(text));
    assert!(written.contains(&para(NEXT, GAMMA)));
}

#[test]
fn clearing_bookmarks_without_typing_removes_the_pair() {
    let run = "<w:r><w:t>Be</w:t><w:t>ta</w:t></w:r>";
    assert_cleared(&open(&format!("{START}{run}{END}")), "Beta");
}

#[test]
fn clearing_bookmarks_after_typing_keeps_the_insert() {
    let session = open(&format!("{START}{BETA}{END}"));
    prepend(&session, "X");
    assert_cleared(&session, "XBeta");
}

#[test]
fn the_ordinary_writer_patches_an_interior_replacement() {
    let run = r#"<w:r w:rsidR="00001234"><w:t>abc</w:t></w:r>"#;
    let source = package(&format!("{START}{run}{END}"));
    let doc = EditingDoc::new(7);
    seed_from_docx(&doc, &source).unwrap();
    doc.replace_range(
        &EditCtx::local("Editor", "2026-01-01T00:00:00Z"),
        StoryRange::new("body", 1, 2),
        "X",
    )
    .unwrap();
    let plan = doc.paragraph_save_plan();
    let part = &plan.spliced_parts[0];
    assert_eq!(part.paragraph_patches.len(), 1);
    let mut request = writer_request(&source, 1, "aXc");
    request.paragraph_ids = Some(plan.into());
    let saved = write_docx_s13(request, &source).unwrap();
    assert_eq!(xml(&saved), xml(&source).replace("abc", "aXc"));
}

fn writer_request(source: &[u8], run: usize, text: &str) -> S13SaveRequest {
    let package = parse_docx_s9_wire(
        source,
        S9ParseOptions {
            source_ordinals: true,
            ..Default::default()
        },
    )
    .unwrap()
    .document
    .package;
    let mut document = serde_json::to_value(package.document).unwrap();
    document["content"][0]["content"][run]["content"][0]["text"] = json!(text);
    document["sections"] = Value::Null;
    serde_json::from_value(json!({
        "determinism": {"seed": "0".repeat(64), "now": "2000-01-01T00:00:00.000Z"},
        "document": document,
        "relationshipEntries": package.relationship_entries,
        "options": {"updateModifiedDate": false}
    }))
    .unwrap()
}

#[test]
fn a_native_endpoint_patch_cannot_fall_back_through_json() {
    let run = r#"<w:r w:rsidR="00001234"><w:t>Beta</w:t></w:r>"#;
    let source = package(&format!("{START}{run}{END}"));
    let doc = EditingDoc::new(7);
    seed_from_docx(&doc, &source).unwrap();
    doc.insert_text(
        &EditCtx::local("Editor", "2026-01-01T00:00:00Z"),
        Position::new("body", 0),
        "X",
        FormatPolicy::Inherit,
    )
    .unwrap();
    match doc.save_docx_request(&SessionSaveOptions::default()) {
        Err(error) => assert_bookmark_error(error),
        Ok(Some(request)) => {
            let json = serde_json::to_string(&request).unwrap();
            assert_eq!(
                write_docx_s13_json(&json, &source).unwrap_err(),
                "canonical encoding failed: S13 package save: unsafe boundary bookmark splice"
            );
        }
        Ok(None) => panic!("missing edit"),
    }
}

#[test]
fn two_bookmark_starts_keep_the_ordinary_json_replacement() {
    let other = r#"<w:bookmarkStart w:id="10" w:name="other"/>"#;
    let stop = r#"<w:bookmarkEnd w:id="10"/>"#;
    let source = Package::new(
        &[
            para(ID, &format!("{START}{other}{BETA}")),
            para(NEXT, &format!("{GAMMA}{stop}{END}")),
        ]
        .concat(),
    )
    .bytes();
    let doc = EditingDoc::new(7);
    seed_from_docx(&doc, &source).unwrap();
    doc.insert_text(
        &EditCtx::local("Editor", "2026-01-01T00:00:00Z"),
        Position::new("body", 2),
        "X",
        FormatPolicy::Inherit,
    )
    .unwrap();
    let mut plan = doc.paragraph_save_plan();
    let patch = &mut plan.spliced_parts[0].paragraph_patches[0];
    let markers = &patch.seed.properties["bookmarks"];
    assert_eq!(markers[0]["kind"], "start");
    assert_eq!(markers[1]["kind"], "start");
    assert_ne!(markers[0]["id"], markers[1]["id"]);
    let edit = &mut patch.text_edits[0];
    edit.from = 0;
    edit.to = 0;
    edit.donor = DonorV1::At { at: 0 };
    let result = UnitV1::Text {
        text: "XBeta".to_owned(),
        attrs: edit.insert[0].attrs.clone(),
    };
    patch.result_sha256 = result_sha256(&[result], &patch.seed.properties);
    let mut request = writer_request(&source, 2, "XBeta");
    request.paragraph_ids = Some(plan.into());
    let write = |request: &S13SaveRequest| {
        xml(&write_docx_s13_json(&serde_json::to_string(request).unwrap(), &source).unwrap())
    };
    let saved = write(&request);
    assert!(saved.contains(">XBeta</w:t>"));
    assert_eq!(saved.matches("<w:bookmarkStart ").count(), 2);
    assert_eq!(saved.matches("<w:bookmarkEnd ").count(), 2);
    request.paragraph_ids.as_mut().unwrap().spliced_parts[0]
        .paragraph_patches
        .clear();
    assert_eq!(saved, write(&request));
}

#[test]
fn replacing_all_the_text_with_a_prefixed_copy_is_refused() {
    let session = open(&format!("{START}{END}{BETA}"));
    session
        .replace_range("body", ID, 0, ID, 4, "XBeta", None, None)
        .unwrap();
    assert_bookmark_error(save(&session).unwrap_err());
}

#[test]
fn retyping_a_deleted_paragraph_is_refused() {
    let session = open(&format!("{START}{END}{BETA}"));
    session
        .delete_range("body", ID, 0, ID, 4, None, None)
        .unwrap();
    prepend(&session, "XBeta");
    assert_bookmark_error(save(&session).unwrap_err());
}

#[test]
fn deleting_adjacent_text_alongside_a_bookmark_edit_is_refused() {
    let session = open(&format!("{START}{BETA}{END}"));
    prepend(&session, "X");
    session
        .delete_range("body", NEXT, 0, NEXT, 5, None, None)
        .unwrap();
    assert_bookmark_error(save(&session).unwrap_err());
}

#[test]
fn a_prepend_requiring_new_space_markup_is_refused() {
    let session = open(&format!("{START}{BETA}{END}"));
    prepend(&session, " X");
    assert_bookmark_error(save(&session).unwrap_err());
}

#[test]
fn invalid_text_beside_an_untouched_bookmark_is_a_write_error() {
    let session = open(&format!("{START}{BETA}{END}"));
    session
        .insert_text("body", NEXT, 0, "\u{1}", None, None)
        .unwrap();
    assert!(
        matches!(save(&session), Err(SessionSaveError::Write(message))
            if message.contains("invalid inserted XML scalar"))
    );
}

#[test]
fn a_mixed_bookmark_edit_is_refused_before_writing_invalid_adjacent_text() {
    let session = open(&format!("{START}{BETA}{END}"));
    prepend(&session, "X");
    session
        .insert_text("body", NEXT, 0, "\u{1}", None, None)
        .unwrap();
    assert_bookmark_error(save(&session).unwrap_err());
}
