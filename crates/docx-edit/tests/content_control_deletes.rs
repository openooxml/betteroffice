//! Deletes over a content control follow its `w:lock` (ECMA-376 Part 1, 17.5.2.23), as Word does:
//! an unlocked control goes with the selection around it, one locked against deletion refuses the
//! whole deletion, however deep it lies.

#[allow(dead_code)]
#[path = "support/structured_fixture.rs"]
mod fixture;

use docx_edit::bridge::{RenderEnv, yrs_doc_to_layout_blocks};
use docx_edit::content_controls::ContentControlsOptions;
use docx_edit::{
    CellLoc, EditCtx, EditFailureCode, EditRequest, EditTextView, EditingDoc, Loc, OpError,
    OpResult, ReadParagraphsRequest, Receipt, RichRun, SegmentContent, StoryRange, TableLocator,
    TableRange, TableReceipt, UndoSession, seed_from_docx,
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

fn table(cell: &str) -> String {
    format!(
        r#"<w:tbl><w:tblGrid><w:gridCol w:w="4000"/><w:gridCol w:w="4000"/></w:tblGrid><w:tr><w:tc>{cell}</w:tc><w:tc>{}</w:tc></w:tr><w:tr><w:tc>{}</w:tc><w:tc>{}</w:tc></w:tr></w:tbl>"#,
        para("0000000A", &run("Beside.")),
        para("0000000B", &run("Below.")),
        para("0000000C", &run("Last cell.")),
    )
}

/// Bodies that hold a control with this lock at every depth, each with the paragraph "Next." last.
fn holding(lock: &str) -> Vec<(&'static str, String)> {
    let inline = para("00000003", &sdt(lock, &run("words")));
    let block = sdt(lock, &para("00000003", &run("Inside.")));
    let first = para("00000001", &run("First."));
    let in_line = |control: String| {
        para(
            "00000001",
            &format!("{}{control}{}", run("Before "), run(" after.")),
        )
    };
    let around = |held: &str| format!("{first}{held}{}", para("00000004", &run("Behind.")));
    let end = para("00000005", "");
    [
        ("in a line", in_line(sdt(lock, &run("words")))),
        (
            "in an inline control",
            in_line(sdt(
                "",
                &format!("{}{}", run("cited "), sdt(lock, &run("words"))),
            )),
        ),
        ("a block", around(&block)),
        (
            "a block behind an unlocked one",
            around(&format!("{}{block}", sdt("", &para("00000006", "")))),
        ),
        ("in a block", around(&sdt("", &format!("{block}{end}")))),
        ("in a line of a block", around(&sdt("", &inline))),
        ("in a cell", around(&table(&format!("{block}{end}")))),
        ("in a line of a cell", around(&table(&inline))),
        (
            "in a cell of a table in a block in a cell",
            around(&table(&format!(
                "{}{end}",
                sdt("", &format!("{}{end}", table(&inline)))
            ))),
        ),
    ]
    .map(|(name, body)| (name, format!("{body}{}", para("00000002", &run("Next.")))))
    .into()
}

type Deletion = fn(&EditingDoc, &EditCtx, StoryRange) -> OpResult<Receipt>;

const DELETIONS: [(&str, Deletion); 5] = [
    ("delete", |doc, ctx, range| doc.delete_range(ctx, range)),
    ("type over", |doc, ctx, range| {
        doc.replace_range(ctx, range, "New")
    }),
    ("replace with nothing", |doc, ctx, range| {
        doc.replace_range(ctx, range, "")
    }),
    ("replace with runs", |doc, ctx, range| {
        let run = RichRun {
            text: "New".to_owned(),
            ..RichRun::default()
        };
        doc.replace_range_rich(ctx, range, &[run])
    }),
    ("replace with empty runs", |doc, ctx, range| {
        doc.replace_range_rich(ctx, range, &[RichRun::default()])
    }),
];

/// Direct and suggested.
fn contexts() -> [(bool, EditCtx); 2] {
    let ctx = EditCtx::local("Ada", "2026-12-03T00:00:00Z");
    [(false, ctx.clone()), (true, ctx.suggesting())]
}

#[test]
fn a_control_locked_against_deletion_refuses_the_whole_deletion_at_every_depth() {
    for lock in ["sdtLocked", "sdtContentLocked", "contentLocked", ""] {
        let locked = lock.starts_with("sdt");
        for (place, body) in holding(lock) {
            for (way, delete) in DELETIONS {
                for (suggested, ctx) in contexts() {
                    let case = format!("{lock:?} {place}, {way}, suggested {suggested}");
                    let doc = seeded(&body);
                    let before = (doc.version(), doc.encode_state_as_update_v1());
                    let range = StoryRange::new("body", 2, next_paragraph(&doc) + 2);
                    let outcome = delete(&doc, &ctx, range);
                    if !locked {
                        assert!(outcome.is_ok(), "{case}: {outcome:?}");
                        continue;
                    }
                    assert!(matches!(outcome, Err(OpError::LockedSdt)), "{case}");
                    let after = (doc.version(), doc.encode_state_as_update_v1());
                    assert!(after == before, "{case}: something was written");
                    assert!(listed_revision_ids(&doc).is_empty(), "{case}");
                    let text = StoryRange::new("body", 0, 2);
                    delete(&doc, &ctx, text).unwrap_or_else(|error| panic!("{case}: {error:?}"));
                    yrs_doc_to_layout_blocks(&doc, "body", &RenderEnv::default()).unwrap();
                }
            }
        }
    }
}

#[test]
fn deleting_cells_that_hold_a_control_locked_against_deletion_is_refused() {
    type Change = fn(&EditingDoc, &EditCtx) -> OpResult<TableReceipt>;
    fn cells(row: u32, column: u32) -> TableRange {
        TableRange::cell(CellLoc::new("body", 0, row, column))
    }
    // The control lies in the first cell of a table with two rows and two columns.
    let changes: [(&str, bool, Change); 5] = [
        ("its row", true, |doc, ctx| {
            doc.delete_row(ctx, &cells(0, 1))
        }),
        ("its column", true, |doc, ctx| {
            doc.delete_column(ctx, &cells(1, 0))
        }),
        ("the table", true, |doc, ctx| {
            doc.delete_table(ctx, &TableLocator::new("body", 0))
        }),
        ("the other row", false, |doc, ctx| {
            doc.delete_row(ctx, &cells(1, 0))
        }),
        ("the other column", false, |doc, ctx| {
            doc.delete_column(ctx, &cells(0, 1))
        }),
    ];
    for lock in ["sdtLocked", "sdtContentLocked", "contentLocked", ""] {
        for (place, body) in holding(lock) {
            if !place.contains("cell") {
                continue;
            }
            for (what, takes_it, change) in changes {
                for (suggested, ctx) in contexts() {
                    if suggested && what.contains("column") {
                        continue;
                    }
                    let case = format!("{lock:?} {place}, {what}, suggested {suggested}");
                    let doc = seeded(&body);
                    let before = doc.encode_state_as_update_v1();
                    let outcome = change(&doc, &ctx);
                    if takes_it && lock.starts_with("sdt") {
                        assert!(matches!(outcome, Err(OpError::LockedSdt)), "{case}");
                        assert!(doc.encode_state_as_update_v1() == before, "{case}");
                    } else {
                        assert!(outcome.is_ok(), "{case}: {outcome:?}");
                    }
                }
            }
        }
    }
}

#[test]
fn a_suggestion_passes_over_a_control_that_is_struck_already() {
    let struck = format!(
        r#"<w:del w:id="5" w:author="Bob" w:date="2026-01-01T00:00:00Z">{}</w:del>"#,
        sdt(
            "sdtLocked",
            r#"<w:r><w:delText xml:space="preserve">gone</w:delText></w:r>"#
        )
    );
    let body = para(
        "00000001",
        &format!("{}{struck}{}", run("A"), run(" after.")),
    );
    let [(_, direct), (_, suggesting)] = contexts();
    let range = || StoryRange::new("body", 1, 4);
    for (way, delete) in DELETIONS {
        let doc = seeded(&body);
        let before = doc.encode_state_as_update_v1();
        let outcome = delete(&doc, &direct, range());
        assert!(matches!(outcome, Err(OpError::LockedSdt)), "{way}");
        assert!(doc.encode_state_as_update_v1() == before, "{way}");
        delete(&doc, &suggesting, range()).unwrap_or_else(|error| panic!("{way}: {error:?}"));
        assert_eq!(controls(&doc), 1, "{way}");
        assert!(listed_revision_ids(&doc).len() > 1, "{way}");
    }
}

#[test]
fn a_suggestion_passes_over_a_row_that_is_struck_already() {
    let struck = format!(
        r#"<w:tr><w:trPr><w:del w:id="5" w:author="Bob" w:date="2026-01-01T00:00:00Z"/></w:trPr><w:tc>{}</w:tc></w:tr>"#,
        para("0000000A", &sdt("sdtLocked", &run("gone")))
    );
    let body = format!(
        r#"<w:tbl><w:tblGrid><w:gridCol w:w="4000"/></w:tblGrid>{struck}<w:tr><w:tc>{}</w:tc></w:tr></w:tbl>{}"#,
        para("0000000B", &run("Row")),
        para("00000002", &run("Next."))
    );
    let [(_, direct), (_, suggesting)] = contexts();
    let table = TableLocator::new("body", 0);
    let doc = seeded(&body);
    assert!(matches!(
        doc.delete_table(&direct, &table),
        Err(OpError::LockedSdt)
    ));
    doc.delete_table(&suggesting, &table).unwrap();
    let first = TableRange::cell(CellLoc::new("body", 0, 0, 0));
    assert!(matches!(
        doc.delete_row(&direct, &first),
        Err(OpError::LockedSdt)
    ));
    doc.delete_row(&suggesting, &first).unwrap();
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

fn assert_tracked_control_delete(doc: &EditingDoc) {
    let segments = doc.story_segments("body").unwrap();
    assert_eq!(
        segment_order(doc),
        ["Before ", "sdt", " after.", "00000001", "Next.", "00000002"]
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
    assert_eq!(deleted, [true, true, true, false, false, false]);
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
fn an_empty_replacement_over_a_control_leaves_what_a_deletion_leaves() {
    let body = format!(
        "{}{}",
        sdt("", &para("00000003", &run("Inside."))),
        para("00000002", &run("Next."))
    );
    let results = DELETIONS
        .iter()
        .filter(|(way, _)| *way == "delete" || way.contains("nothing") || way.contains("empty"))
        .map(|(_, delete)| {
            let doc = seeded(&body);
            let range = StoryRange::new("body", 0, 3);
            let receipt = delete(&doc, &EditCtx::local("", ""), range).unwrap();
            (segment_order(&doc), receipt.range)
        })
        .collect::<Vec<_>>();
    assert_eq!(results.len(), 3);
    assert_eq!(results[0].0, ["xt.", "00000002"]);
    assert!(results.iter().all(|result| *result == results[0]));
}

#[test]
fn text_typed_over_a_control_and_a_paragraph_keeps_the_block_behind_them() {
    let table = table(&para("00000004", &run("Cell.")));
    let control = sdt("unlocked", &para("00000004", &run("Unlocked.")));
    for (kind, block) in [("table", table), ("blockSdt:unlocked", control)] {
        let doc = seeded(&format!(
            "{}{}{block}{}",
            sdt("", &para("00000003", &run("Inside."))),
            para("00000001", &run("Old")),
            para("00000002", &run("Tail."))
        ));
        let range = StoryRange::new("body", 0, next_paragraph(&doc));
        doc.replace_range(&EditCtx::local("", ""), range, "New")
            .unwrap();
        assert_eq!(
            segment_order(&doc),
            ["New", "00000001", kind, "Tail.", "00000002"]
        );
    }
}

#[test]
fn a_tracked_deletion_marks_an_unlocked_control_deleted() {
    let doc = open("");
    let ctx = EditCtx::local("Ada", "2026-12-03T00:00:00Z").suggesting();
    doc.delete_range(&ctx, StoryRange::new("body", 0, WORDS))
        .unwrap();
    assert_eq!(accepted(&doc)[0], "");
    assert_tracked_control_delete(&doc);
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
