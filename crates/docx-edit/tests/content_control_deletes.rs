//! Deletes over a content control follow its `w:lock` (ECMA-376 Part 1, 17.5.2.23), as Word does:
//! an unlocked control goes with the selection around it, one locked against deletion stays.

#[allow(dead_code)]
#[path = "support/structured_fixture.rs"]
mod fixture;

use docx_edit::bridge::{RenderEnv, yrs_doc_to_layout_blocks};
use docx_edit::content_controls::ContentControlsOptions;
use docx_edit::{
    EditCtx, EditFailureCode, EditRequest, EditTextView, EditingDoc, Loc, ReadParagraphsRequest,
    RichRun, SegmentContent, StoryRange, UndoSession, seed_from_docx,
};
use fixture::{Package, para, run};
use serde_json::json;
use yrs::Any;

/// "Before " is units 0 to 6, the control 7, " after." 8 to 14 and the paragraph mark 15.
const WORDS: u32 = 15;
const PARAGRAPH: u32 = 16;
const OLE: &str = r#"<w:r><w:object><o:OLEObject xmlns:o="urn:schemas-microsoft-com:office:office" Type="Embed" ProgID="Eq"/></w:object></w:r>"#;

fn sdt(lock: &str, content: &str) -> String {
    let lock = match lock {
        "" => String::new(),
        value => format!(r#"<w:lock w:val="{value}"/>"#),
    };
    format!(
        r#"<w:sdt><w:sdtPr><w:tag w:val="cite"/>{lock}</w:sdtPr><w:sdtContent>{content}</w:sdtContent></w:sdt>"#
    )
}

fn seeded(body: &str) -> EditingDoc {
    let doc = EditingDoc::new(4242);
    seed_from_docx(&doc, &Package::new(body).bytes()).unwrap();
    doc
}

/// A paragraph holding a control with this lock between two runs, and a paragraph after it.
fn open(lock: &str) -> EditingDoc {
    open_holding(&sdt(lock, &run("cited words")))
}

/// The same paragraph, the control given whole.
fn open_holding(control: &str) -> EditingDoc {
    let body = format!(
        "{}{}",
        para(
            "00000001",
            &format!("{}{control}{}", run("Before "), run(" after."))
        ),
        para("00000002", &run("Next."))
    );
    seeded(&body)
}

/// The index of the first unit of the paragraph "Next.".
fn next_paragraph(doc: &EditingDoc) -> u32 {
    doc.locate(&Loc::new("body", "00000002", 0)).unwrap().index
}

fn renders(doc: &EditingDoc) {
    yrs_doc_to_layout_blocks(doc, "body", &RenderEnv::default()).unwrap();
}

fn controls(doc: &EditingDoc) -> usize {
    doc.list_content_controls(&ContentControlsOptions::default())
        .unwrap()
        .content
        .controls
        .len()
}

fn listed_revision_ids(doc: &EditingDoc) -> Vec<String> {
    doc.list_revisions()
        .unwrap()
        .into_iter()
        .map(|revision| revision.change.revision_id)
        .collect()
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

fn segment_order(doc: &EditingDoc) -> Vec<String> {
    doc.story_segments("body")
        .unwrap()
        .into_iter()
        .map(|segment| match segment.content {
            SegmentContent::Text(text) => text,
            SegmentContent::Pilcrow(mark) => mark.para_id,
            SegmentContent::OtherEmbed { kind, payload } => match payload.get("lock") {
                Some(Any::String(lock)) => format!("{kind}:{lock}"),
                _ => kind,
            },
        })
        .collect()
}

fn assert_tracked_control_delete(doc: &EditingDoc, control: &str, control_deleted: bool) {
    let segments = doc.story_segments("body").unwrap();
    assert_eq!(
        segment_order(doc),
        [
            "Before ", control, " after.", "00000001", "Next.", "00000002"
        ]
    );
    let revision_ids: Vec<_> = segments
        .iter()
        .map(|segment| match segment.attributes.get("del") {
            Some(Any::Map(stamp)) => {
                let Some(Any::String(id)) = stamp.get("id") else {
                    panic!("deletion stamp has no revision ID");
                };
                Some(id)
            }
            _ => None,
        })
        .collect();
    let deleted: Vec<_> = revision_ids.iter().map(Option::is_some).collect();
    assert_eq!(deleted, [true, control_deleted, true, false, false, false]);
    assert_eq!(revision_ids[0], revision_ids[2]);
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
fn a_range_delete_removes_an_unlocked_control_holding_an_ole_object() {
    let doc = open_holding(&sdt("unlocked", OLE));
    let segments = doc.story_segments("body").unwrap();
    assert!(matches!(
        &segments[1].content,
        SegmentContent::OtherEmbed { kind, payload }
            if kind == "sdt"
                && matches!(payload.get("content"), Some(Any::Array(items))
                    if matches!(items.as_ref(), [Any::Map(item)]
                        if item.get("kind") == Some(&Any::from("opaqueDrawing"))))
    ));
    doc.delete_range(&EditCtx::local("", ""), StoryRange::new("body", 0, WORDS))
        .unwrap();
    assert_eq!(segment_order(&doc), ["00000001", "Next.", "00000002"]);
}

#[test]
fn a_range_delete_removes_a_control_with_an_unknown_lock_value() {
    let doc = open("futureLock");
    assert_eq!(segment_order(&doc)[1], "sdt:futureLock");
    doc.delete_range(&EditCtx::local("", ""), StoryRange::new("body", 0, WORDS))
        .unwrap();
    assert_eq!(segment_order(&doc), ["00000001", "Next.", "00000002"]);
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
    for (lock, left, control) in [("", "", "sdt"), ("sdtLocked", "\u{FFFC}", "sdt:sdtLocked")] {
        let doc = open(lock);
        let ctx = EditCtx::local("Ada", "2026-12-03T00:00:00Z").suggesting();
        doc.delete_range(&ctx, StoryRange::new("body", 0, WORDS))
            .unwrap();
        assert_eq!(accepted(&doc)[0], left, "{lock}");
        assert_tracked_control_delete(&doc, control, lock.is_empty());
    }
}

#[test]
fn a_tracked_deletion_of_only_a_locked_control_reports_no_revision() {
    let doc = seeded(&para("00000001", &sdt("sdtLocked", &run("x"))));
    let ctx = EditCtx::local("Ada", "2026-12-03T00:00:00Z").suggesting();
    let receipt = doc
        .delete_range(&ctx, StoryRange::new("body", 0, 1))
        .unwrap();
    assert_eq!(segment_order(&doc), ["sdt:sdtLocked", "00000001"]);
    assert_eq!(receipt.revision_ids, listed_revision_ids(&doc));
    assert!(receipt.revision_ids.is_empty());
}

#[test]
fn a_tracked_deletion_of_a_locked_control_and_text_reports_the_text_revision() {
    let doc = open("sdtLocked");
    let ctx = EditCtx::local("Ada", "2026-12-03T00:00:00Z").suggesting();
    let receipt = doc
        .delete_range(&ctx, StoryRange::new("body", 7, WORDS))
        .unwrap();
    assert_eq!(accepted(&doc)[0], "Before \u{FFFC}");
    assert_eq!(receipt.revision_ids.len(), 1);
    assert_eq!(receipt.revision_ids, listed_revision_ids(&doc));
}

#[test]
fn a_tracked_replacement_of_only_a_locked_control_reports_only_the_insertion() {
    let ctx = EditCtx::local("Ada", "2026-12-03T00:00:00Z").suggesting();
    for rich in [false, true] {
        for text in ["New", ""] {
            let doc = open("sdtLocked");
            let range = StoryRange::new("body", 7, 8);
            let receipt = if rich {
                doc.replace_range_rich(
                    &ctx,
                    range,
                    &[RichRun {
                        text: text.to_owned(),
                        ..RichRun::default()
                    }],
                )
            } else {
                doc.replace_range(&ctx, range, text)
            }
            .unwrap();
            assert_eq!(accepted(&doc)[0], format!("Before \u{FFFC}{text} after."));
            assert_eq!(receipt.revision_ids, listed_revision_ids(&doc));
            assert_eq!(receipt.revision_ids.len(), usize::from(!text.is_empty()));
        }
    }
}

#[test]
fn an_edit_batch_refuses_to_delete_a_paragraph_holding_an_unlocked_text_control() {
    for lock in ["", "unlocked"] {
        let doc = open(lock);
        let refusal = doc
            .apply_edits(&delete_first_paragraph(&doc), &UndoSession::new())
            .unwrap()
            .unwrap_err();
        assert_eq!(refusal.failure.code, EditFailureCode::Unsupported, "{lock}");
        assert_eq!(
            accepted(&doc),
            ["Before \u{FFFC} after.", "Next."],
            "{lock}"
        );
        assert_eq!(controls(&doc), 1, "{lock}");
    }
}

fn assert_batch_refuses_deleting_control_content(content: &str) {
    let doc = open_holding(&sdt("unlocked", content));
    let before = doc.story_segments("body").unwrap();
    let refusal = doc
        .apply_edits(&delete_first_paragraph(&doc), &UndoSession::new())
        .unwrap()
        .unwrap_err();
    assert_eq!(refusal.failure.code, EditFailureCode::Unsupported);
    assert_eq!(
        refusal.failure.message,
        r#"deleting the span would destroy a "sdt" embed"#
    );
    assert_eq!(doc.story_segments("body").unwrap(), before);
}

#[test]
fn an_edit_batch_refuses_to_delete_an_unlocked_control_holding_a_field_with_a_locked_result() {
    let child = sdt("sdtLocked", &run("Inside."));
    let field = format!(r#"<w:fldSimple w:instr="QUOTE">{child}</w:fldSimple>"#);
    assert_batch_refuses_deleting_control_content(&field);
}

#[test]
fn an_edit_batch_refuses_to_delete_an_unlocked_control_holding_an_ole_object() {
    assert_batch_refuses_deleting_control_content(OLE);
}

#[test]
fn an_edit_batch_refuses_to_delete_a_control_locked_against_deletion() {
    let doc = open("sdtLocked");
    let refusal = doc
        .apply_edits(&delete_first_paragraph(&doc), &UndoSession::new())
        .unwrap()
        .unwrap_err();
    assert_eq!(refusal.failure.code, EditFailureCode::Unsupported);
    assert_eq!(accepted(&doc), ["Before \u{FFFC} after.", "Next."]);
}

#[test]
fn typing_over_a_selection_led_by_a_locked_block_control_puts_the_text_after_it() {
    let doc = seeded(&format!(
        "{}{}{}{}",
        sdt("sdtLocked", &para("00000003", &run("Inside."))),
        para("00000001", &run("Old.")),
        sdt("sdtContentLocked", &para("00000004", &run("Also inside."))),
        para("00000002", &run("Next."))
    ));
    let next = next_paragraph(&doc);
    doc.replace_range(
        &EditCtx::local("", ""),
        StoryRange::new("body", 0, next + 3),
        "New",
    )
    .unwrap();
    renders(&doc);
    assert_eq!(controls(&doc), 2);
    assert_eq!(
        segment_order(&doc),
        [
            "blockSdt:sdtLocked",
            "New",
            "00000001",
            "blockSdt:sdtContentLocked",
            "xt.",
            "00000002"
        ]
    );
}

#[test]
fn replacing_after_a_kept_block_preserves_the_paragraph_before_an_unlocked_control() {
    let doc = seeded(&format!(
        "{}{}{}{}",
        sdt("sdtLocked", &para("00000003", &run("Inside."))),
        para("00000001", &run("abc")),
        sdt("unlocked", &para("00000004", &run("Unlocked."))),
        para("00000002", &run("Next."))
    ));
    doc.replace_range(
        &EditCtx::local("", ""),
        StoryRange::new("body", 0, next_paragraph(&doc)),
        "New",
    )
    .unwrap();
    assert_eq!(
        segment_order(&doc),
        [
            "blockSdt:sdtLocked",
            "New",
            "00000001",
            "blockSdt:unlocked",
            "Next.",
            "00000002"
        ]
    );
}

#[test]
fn replacing_after_a_kept_block_preserves_the_paragraph_before_a_table() {
    let cell = para("00000004", &run("Cell."));
    let body = format!(
        r#"{}{}<w:tbl><w:tblGrid><w:gridCol w:w="4000"/></w:tblGrid><w:tr><w:tc>{cell}</w:tc></w:tr></w:tbl>{}"#,
        sdt("sdtLocked", &para("00000003", &run("Inside."))),
        para("00000001", &run("Old")),
        para("00000002", &run("Tail.")),
    );
    for leading in [String::new(), sdt("", &para("00000005", &run("Before.")))] {
        let doc = seeded(&format!("{leading}{body}"));
        doc.replace_range(
            &EditCtx::local("", ""),
            StoryRange::new("body", 0, next_paragraph(&doc)),
            "New",
        )
        .unwrap();
        assert_eq!(
            segment_order(&doc),
            [
                "blockSdt:sdtLocked",
                "New",
                "00000001",
                "table",
                "Tail.",
                "00000002"
            ]
        );
    }
}

#[test]
fn an_empty_replacement_leaves_the_same_caret_as_deletion() {
    let body = format!(
        "{}{}",
        sdt("sdtLocked", &para("00000003", &run("Inside."))),
        para("00000002", &run("Next."))
    );
    let ctx = EditCtx::local("", "");
    let range = StoryRange::new("body", 0, 3);
    let deleted = seeded(&body).delete_range(&ctx, range.clone()).unwrap();
    for rich in [false, true] {
        let doc = seeded(&body);
        let receipt = if rich {
            doc.replace_range_rich(
                &ctx,
                range.clone(),
                &[RichRun::default(), RichRun::default()],
            )
        } else {
            doc.replace_range(&ctx, range.clone(), "")
        }
        .unwrap();
        assert_eq!(
            segment_order(&doc),
            ["blockSdt:sdtLocked", "xt.", "00000002"]
        );
        assert_eq!(receipt.range, deleted.range);
        assert_eq!(
            receipt.range.unwrap().start,
            Loc::new("body", "00000002", 0)
        );
    }
}

#[test]
fn a_control_holding_one_locked_against_deletion_is_kept_with_it() {
    let nested = sdt(
        "",
        &format!("{}{}", run("cited "), sdt("sdtLocked", &run("words"))),
    );
    let doc = open_holding(&nested);
    let refusal = doc
        .apply_edits(&delete_first_paragraph(&doc), &UndoSession::new())
        .unwrap()
        .unwrap_err();
    assert_eq!(refusal.failure.code, EditFailureCode::Unsupported);
    assert_eq!(accepted(&doc), ["Before \u{FFFC} after.", "Next."]);
    doc.delete_range(
        &EditCtx::local("", ""),
        StoryRange::new("body", 0, PARAGRAPH),
    )
    .unwrap();
    assert_eq!(accepted(&doc), ["\u{FFFC}Next."]);
}

#[test]
fn replacing_adjacent_unlocked_and_locked_blocks_puts_text_after_the_locked_block() {
    let body = format!(
        "{}{}{}",
        sdt("", &para("00000003", &run("Unlocked."))),
        sdt("sdtLocked", &para("00000004", &run("Locked."))),
        para("00000002", &run("Next."))
    );
    for rich in [false, true] {
        let doc = seeded(&body);
        let ctx = EditCtx::local("", "");
        let range = StoryRange::new("body", 0, 2);
        if rich {
            doc.replace_range_rich(
                &ctx,
                range,
                &[RichRun {
                    text: "New".to_owned(),
                    ..RichRun::default()
                }],
            )
        } else {
            doc.replace_range(&ctx, range, "New")
        }
        .unwrap();
        renders(&doc);
        let segments = doc.story_segments("body").unwrap();
        assert!(matches!(
            &segments[0].content,
            SegmentContent::OtherEmbed { kind, payload }
                if kind == "blockSdt" && payload.get("lock") == Some(&Any::from("sdtLocked"))
        ));
        assert_eq!(accepted(&doc), ["NewNext."]);
        assert_eq!(controls(&doc), 1);
    }
}

#[test]
fn deleting_across_many_locked_inline_controls_removes_every_text_gap() {
    const COUNT: usize = 200;
    let content = format!("{}{}", sdt("sdtLocked", &run("Inside.")), run("gap"));
    let doc = seeded(&para("00000001", &content.repeat(COUNT)));
    doc.delete_range(
        &EditCtx::local("", ""),
        StoryRange::new("body", 0, doc.story_len("body").unwrap() - 1),
    )
    .unwrap();
    assert_eq!(accepted(&doc), ["\u{FFFC}".repeat(COUNT)]);
    assert_eq!(controls(&doc), COUNT);
}

#[test]
fn deleting_an_unlocked_block_removes_its_locked_child_with_it() {
    let child = para("00000003", &sdt("sdtLocked", &run("Inside.")));
    let doc = seeded(&format!(
        "{}{}",
        sdt("", &child),
        para("00000002", &run("Next."))
    ));
    assert_eq!(controls(&doc), 2);
    doc.delete_range(&EditCtx::local("", ""), StoryRange::new("body", 0, 1))
        .unwrap();
    assert_eq!(controls(&doc), 0);
    assert_eq!(accepted(&doc), ["Next."]);
}

#[test]
fn a_batch_refuses_range_delete_and_replace_over_an_inline_control() {
    let doc = open("");
    for op in ["deleteText", "replaceText"] {
        let mut step = json!({
            "op": op,
            "target": {
                "kind": "range",
                "story": "body",
                "start": {"paraId": "00000001", "offset": 0},
                "end": {"paraId": "00000001", "offset": WORDS},
                "view": "accepted"
            }
        });
        if op == "replaceText" {
            step["text"] = json!("New");
        }
        let request = serde_json::from_value(json!({
            "expectVersion": doc.version().as_str(),
            "steps": [step]
        }))
        .unwrap();
        let refusal = doc
            .apply_edits(&request, &UndoSession::new())
            .unwrap()
            .unwrap_err();
        assert_eq!(refusal.failure.code, EditFailureCode::Unsupported, "{op}");
        assert_eq!(accepted(&doc), ["Before \u{FFFC} after.", "Next."]);
    }
}

#[test]
fn plain_delete_removes_unlocked_inline_and_block_controls_and_tracked_delete_stamps_them() {
    let body = format!(
        "{}{}",
        sdt("unlocked", &para("00000003", &run("Block."))),
        para("00000002", &sdt("unlocked", &run("Inline.")))
    );
    for suggesting in [false, true] {
        let doc = seeded(&body);
        let ctx = EditCtx::local("Ada", "2026-12-03T00:00:00Z");
        let ctx = if suggesting { ctx.suggesting() } else { ctx };
        assert_eq!(controls(&doc), 2);
        doc.delete_range(&ctx, StoryRange::new("body", 0, 2))
            .unwrap();
        let stamps: Vec<_> = doc
            .story_segments("body")
            .unwrap()
            .into_iter()
            .filter_map(|segment| match segment.content {
                SegmentContent::OtherEmbed { kind, .. } => Some((
                    kind,
                    matches!(segment.attributes.get("del"), Some(Any::Map(_))),
                )),
                _ => None,
            })
            .collect();
        if suggesting {
            assert_eq!(
                stamps,
                [("blockSdt".to_owned(), true), ("sdt".to_owned(), true)]
            );
        } else {
            assert!(stamps.is_empty());
        }
    }
}

fn names_only_listed(doc: &EditingDoc, ids: &[String]) {
    let listed = listed_revision_ids(doc);
    assert!(
        ids.iter().all(|id| listed.contains(id)),
        "{ids:?} not in {listed:?}"
    );
}

#[test]
fn deleting_own_struck_text_again_names_its_stored_revision() {
    let doc = seeded(&para("00000001", &run("Before after.")));
    let ctx = EditCtx::local("Ada", "2026-12-03T00:00:00Z").suggesting();
    let first = doc
        .delete_range(&ctx, StoryRange::new("body", 0, 7))
        .unwrap();
    let again = doc
        .delete_range(&ctx, StoryRange::new("body", 0, 7))
        .unwrap();
    assert_eq!(first.revision_ids.len(), 1);
    assert_eq!(again.revision_ids, first.revision_ids);
    names_only_listed(&doc, &again.revision_ids);
}

#[test]
fn deleting_own_insertion_beside_own_deletion_names_that_deletion() {
    let doc = seeded(&para("00000001", &run("Before after.")));
    let ctx = EditCtx::local("Ada", "2026-12-03T00:00:00Z").suggesting();
    let deleted = doc
        .delete_range(&ctx, StoryRange::new("body", 0, 7))
        .unwrap();
    doc.replace_range(&ctx, StoryRange::new("body", 7, 7), "Z")
        .unwrap();
    assert_eq!(accepted(&doc), ["Zafter."]);
    let receipt = doc
        .delete_range(&ctx, StoryRange::new("body", 7, 8))
        .unwrap();
    assert_eq!(accepted(&doc), ["after."]);
    assert_eq!(receipt.revision_ids, deleted.revision_ids);
    names_only_listed(&doc, &receipt.revision_ids);
}

#[test]
fn an_empty_replacement_of_locked_controls_around_own_insertion_names_no_revision() {
    let ctx = EditCtx::local("Ada", "2026-12-03T00:00:00Z").suggesting();
    let controls = format!(
        "{}{}",
        sdt("sdtLocked", &run("one")),
        sdt("sdtLocked", &run("two"))
    );
    for mode in ["delete", "plain", "rich"] {
        let doc = open_holding(&controls);
        doc.replace_range(&ctx, StoryRange::new("body", 8, 8), "Z")
            .unwrap();
        assert_eq!(
            accepted(&doc)[0],
            "Before \u{FFFC}Z\u{FFFC} after.",
            "{mode}"
        );
        let range = StoryRange::new("body", 7, 10);
        let receipt = match mode {
            "delete" => doc.delete_range(&ctx, range),
            "plain" => doc.replace_range(&ctx, range, ""),
            _ => doc.replace_range_rich(&ctx, range, &[RichRun::default()]),
        }
        .unwrap();
        assert_eq!(
            accepted(&doc)[0],
            "Before \u{FFFC}\u{FFFC} after.",
            "{mode}"
        );
        assert!(receipt.revision_ids.is_empty(), "{mode}");
        names_only_listed(&doc, &receipt.revision_ids);
    }
}
