//! Deletes over a content control follow its `w:lock` (ECMA-376 Part 1, 17.5.2.23), as Word does:
//! an unlocked control goes with the selection around it, one locked against deletion stays.

#[allow(dead_code)]
#[path = "support/structured_fixture.rs"]
mod fixture;

use docx_edit::content_controls::ContentControlsOptions;
use docx_edit::{
    EditCtx, EditFailureCode, EditRequest, EditTextView, EditingDoc, ReadParagraphsRequest,
    StoryRange, UndoSession, seed_from_docx,
};
use fixture::{Package, para, run};
use serde_json::json;

/// "Before " is units 0 to 6, the control 7, " after." 8 to 14 and the paragraph mark 15.
const WORDS: u32 = 15;
const PARAGRAPH: u32 = 16;

/// A paragraph holding a control with this lock between two runs, and a paragraph after it.
fn open(lock: &str) -> EditingDoc {
    let lock = match lock {
        "" => String::new(),
        value => format!(r#"<w:lock w:val="{value}"/>"#),
    };
    let control = format!(
        r#"<w:sdt><w:sdtPr><w:tag w:val="cite"/>{lock}</w:sdtPr><w:sdtContent>{}</w:sdtContent></w:sdt>"#,
        run("cited words")
    );
    let body = format!(
        "{}{}",
        para(
            "00000001",
            &format!("{}{control}{}", run("Before "), run(" after."))
        ),
        para("00000002", &run("Next."))
    );
    let doc = EditingDoc::new(4242);
    seed_from_docx(&doc, &Package::new(&body).bytes()).unwrap();
    doc
}

fn controls(doc: &EditingDoc) -> usize {
    doc.list_content_controls(&ContentControlsOptions::default())
        .unwrap()
        .content
        .controls
        .len()
}

fn accepted(doc: &EditingDoc) -> Vec<String> {
    doc.read_paragraphs(&ReadParagraphsRequest {
        story: Some("body".to_owned()),
        para_ids: None,
        view: EditTextView::Accepted,
    })
    .unwrap()
    .paragraphs
    .into_iter()
    .map(|paragraph| paragraph.text)
    .collect()
}

fn delete_first_paragraph(doc: &EditingDoc) -> EditRequest {
    serde_json::from_value(json!({
        "expectVersion": doc.version().as_str(),
        "steps": [{
            "op": "deleteParagraphs",
            "story": "body",
            "firstParaId": "00000001",
            "lastParaId": "00000001"
        }]
    }))
    .unwrap()
}

#[test]
fn deleting_a_paragraph_takes_an_unlocked_control_with_it() {
    for lock in ["", "unlocked", "contentLocked"] {
        let doc = open(lock);
        doc.delete_range(
            &EditCtx::local("", ""),
            StoryRange::new("body", 0, PARAGRAPH),
        )
        .unwrap();
        assert_eq!(accepted(&doc), ["Next."], "{lock}");
        assert_eq!(controls(&doc), 0, "{lock}");
    }
}

#[test]
fn deleting_a_paragraph_keeps_a_control_locked_against_deletion() {
    for lock in ["sdtLocked", "sdtContentLocked"] {
        let doc = open(lock);
        doc.delete_range(
            &EditCtx::local("", ""),
            StoryRange::new("body", 0, PARAGRAPH),
        )
        .unwrap();
        assert_eq!(accepted(&doc), ["\u{FFFC}Next."], "{lock}");
        assert_eq!(controls(&doc), 1, "{lock}");
    }
}

#[test]
fn typing_over_a_locked_control_keeps_it_after_the_new_text() {
    let doc = open("sdtLocked");
    doc.replace_range(
        &EditCtx::local("", ""),
        StoryRange::new("body", 0, WORDS),
        "New",
    )
    .unwrap();
    assert_eq!(accepted(&doc), ["New\u{FFFC}", "Next."]);
    assert_eq!(controls(&doc), 1);
}

#[test]
fn a_tracked_deletion_does_not_mark_a_locked_control_deleted() {
    for (lock, left) in [("", ""), ("sdtLocked", "\u{FFFC}")] {
        let doc = open(lock);
        let ctx = EditCtx::local("Ada", "2026-12-03T00:00:00Z").suggesting();
        doc.delete_range(&ctx, StoryRange::new("body", 0, WORDS))
            .unwrap();
        assert_eq!(accepted(&doc)[0], left, "{lock}");
    }
}

#[test]
fn an_edit_batch_deletes_a_paragraph_holding_an_unlocked_control() {
    let doc = open("");
    let applied = doc
        .apply_edits(&delete_first_paragraph(&doc), &UndoSession::new())
        .unwrap();
    assert!(applied.is_ok(), "{applied:?}");
    assert_eq!(accepted(&doc), ["Next."]);
    assert_eq!(controls(&doc), 0);
}

#[test]
fn an_edit_batch_refuses_to_delete_a_control_locked_against_deletion() {
    let doc = open("sdtLocked");
    let refusal = doc
        .apply_edits(&delete_first_paragraph(&doc), &UndoSession::new())
        .unwrap()
        .unwrap_err();
    assert_eq!(refusal.failure.code, EditFailureCode::LockedTarget);
    assert_eq!(accepted(&doc), ["Before \u{FFFC} after.", "Next."]);
}
