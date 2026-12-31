use pptx_edit::{
    DeckSession, EditCtx, EditError, EditFailureCode, EditOutcome, EditRequest, EditTarget,
    PresetShapeDraft, ProposalEdit, ProposalRequest, ShapeDraft, ShapeRect, ShapeSnapshot,
    TableDraft, TableInsertPosition, TextParagraphDraft, TextRunDraft, TextRunSnapshot, TextStyle,
    TextStylePatch,
};
use pptx_parse::{GraphicFrameData, Table};
use serde_json::{Value, json};
use yrs::{Map, ReadTxn, Transact};

const DECK: &[u8] = include_bytes!("../../../apps/demo/public/betteroffice-demo.pptx");
const STYLE: &str = "{5C22544A-7EE6-4342-B048-85BDC9FD1C3A}";
const RECT: ShapeRect = ShapeRect {
    x: 100_000,
    y: 200_000,
    width: 4_000_000,
    height: 1_000_001,
};

fn draft() -> TableDraft {
    TableDraft {
        name: "Sales".into(),
        rect: RECT,
        rows: 2,
        columns: 3,
        cells: vec![
            vec!["Region".into(), "Q1 & Q2".into(), "Q3".into()],
            vec!["North".into()],
        ],
    }
}

fn local() -> EditCtx {
    EditCtx::local("test")
}

fn open(client_id: u64) -> (DeckSession, String) {
    let deck = DeckSession::open(DECK, client_id).unwrap();
    let slide = deck.snapshot().unwrap().slides[0].id.clone();
    (deck, slide)
}

fn last(deck: &DeckSession, slide: usize) -> ShapeSnapshot {
    let snapshot = deck.snapshot().unwrap();
    snapshot.slides[slide].shapes.last().unwrap().clone()
}

fn table(shape: &ShapeSnapshot) -> &Table {
    match &shape.graphic {
        Some(GraphicFrameData::Table(table)) => table,
        other => panic!("not a table: {other:?}"),
    }
}

fn texts(shape: &ShapeSnapshot) -> Vec<String> {
    shape
        .text_stories
        .iter()
        .map(|story| {
            let runs = |paragraph: &pptx_edit::ParagraphSnapshot| {
                paragraph.runs.iter().map(|run| run.text.clone()).collect()
            };
            story
                .paragraphs
                .iter()
                .map(runs)
                .collect::<Vec<String>>()
                .join("\n")
        })
        .collect()
}

fn slide_xml(bytes: &[u8], number: usize) -> String {
    let path = format!("ppt/slides/slide{number}.xml");
    let parts = ooxml_opc::unzip_parts(bytes).unwrap();
    let (_, xml) = parts.into_iter().find(|(name, _)| *name == path).unwrap();
    String::from_utf8(xml).unwrap()
}

fn edit(deck: &DeckSession, steps: Value) -> EditOutcome {
    let request: EditRequest =
        serde_json::from_value(json!({"expectVersion": deck.version(), "steps": steps})).unwrap();
    deck.apply_edits(&request).unwrap()
}

#[test]
fn a_new_table_saves_and_reopens_the_same() {
    let (deck, slide) = open(901);
    let receipt = deck.add_table(&local(), &slide, &draft()).unwrap();
    let added = last(&deck, 0);
    assert_eq!(added.id, receipt.shape_id);
    assert_eq!(table(&added).grid, [1_333_333, 1_333_333, 1_333_334]);
    let heights: Vec<_> = table(&added).rows.iter().map(|row| row.height).collect();
    assert_eq!(heights, [500_000, 500_001]);

    let saved = deck.save().unwrap();
    let xml = slide_xml(&saved, 1);
    assert!(xml.contains(&format!("<a:tableStyleId>{STYLE}</a:tableStyleId>")));
    assert!(xml.contains("<a:t>Q1 &amp; Q2</a:t>"));

    let reopened = DeckSession::open(&saved, 902).unwrap();
    let after = last(&reopened, 0);
    assert_eq!(table(&after).grid, table(&added).grid);
    assert_eq!(table(&after).properties, table(&added).properties);
    assert_eq!(texts(&after), ["Region", "Q1 & Q2", "Q3", "North", "", ""]);
    assert_eq!(texts(&added), texts(&after));
    assert_eq!(
        (after.x, after.y, after.width, after.height),
        (RECT.x, RECT.y, RECT.width, RECT.height)
    );
    let reopened_slide = &reopened.snapshot().unwrap().slides[0].id;
    for cell in [0, 3] {
        let run = |deck: &DeckSession, slide: &str, shape: &ShapeSnapshot| {
            let story = &shape.text_stories[cell].id;
            let story = deck.story_formatting(slide, &shape.id, story).unwrap();
            story.paragraphs[0].runs[0].style.clone()
        };
        assert_eq!(
            run(&deck, &slide, &added),
            run(&reopened, reopened_slide, &after)
        );
    }
    let header = deck
        .story_formatting(&slide, &added.id, &added.text_stories[0].id)
        .unwrap();
    assert_eq!(header.paragraphs[0].runs[0].style.bold, Some(true));
}

#[test]
fn one_undo_removes_a_new_table_and_redo_restores_it() {
    let (deck, slide) = open(903);
    let before = deck.snapshot().unwrap();
    deck.add_table(&local(), &slide, &draft()).unwrap();
    let after = deck.snapshot().unwrap();
    assert!(deck.undo());
    assert_eq!(deck.snapshot().unwrap(), before);
    assert!(deck.redo());
    assert_eq!(deck.snapshot().unwrap(), after);
}

#[test]
fn a_new_table_takes_row_column_and_text_edits_before_and_after_saving() {
    let edit = |deck: &DeckSession, slide: &str| {
        let id = last(deck, 0).id;
        let after = TableInsertPosition::After;
        deck.insert_table_row(&local(), slide, &id, 1, after, &["South".into()])
            .unwrap();
        deck.insert_table_column(&local(), slide, &id, 2, after, &["Q4".into()])
            .unwrap();
        deck.delete_table_column(&local(), slide, &id, 1).unwrap();
        let story = last(deck, 0).text_stories[4].id.clone();
        deck.insert_text(&local(), &story, 0, "12", &TextStyle::default())
            .unwrap();
        let patch = TextStylePatch {
            italic: Some(true),
            ..TextStylePatch::default()
        };
        deck.format_text(&local(), &story, 0, 2, &patch).unwrap();
        let first = last(deck, 0).text_stories[0].id.clone();
        deck.insert_paragraph_break(&local(), &first, 6).unwrap();
    };
    let expected = ["Region\n", "Q3", "Q4", "North", "12", "", "South", "", ""];
    let (deck, slide) = open(904);
    deck.add_table(&local(), &slide, &draft()).unwrap();
    let fresh = deck.save().unwrap();
    let blank = deck.snapshot().unwrap();
    edit(&deck, &slide);
    let saved = DeckSession::open(&deck.save().unwrap(), 905).unwrap();

    let reopened = DeckSession::open(&fresh, 906).unwrap();
    let reopened_slide = reopened.snapshot().unwrap().slides[0].id.clone();
    edit(&reopened, &reopened_slide);
    let resaved = DeckSession::open(&reopened.save().unwrap(), 907).unwrap();

    for current in [&deck, &saved, &reopened, &resaved] {
        let shape = last(current, 0);
        assert_eq!(texts(&shape), expected);
        assert_eq!(table(&shape).grid.len(), 3);
        assert_eq!(table(&shape).rows.len(), 3);
        let run = &shape.text_stories[4].paragraphs[0].runs[0];
        assert_eq!(run.style.italic, Some(true));
    }
    assert_eq!(table(&last(&saved, 0)).grid, table(&last(&deck, 0)).grid);
    while deck.snapshot().unwrap() != blank {
        assert!(deck.undo());
    }
}

#[test]
fn a_shared_session_refuses_a_new_table() {
    let (deck, slide) = open(931);
    deck.set_collaborative().unwrap();
    let before = deck.snapshot().unwrap();
    let refused = EditError::CollaborativeStructureOperation;
    let error = deck.add_table(&local(), &slide, &draft()).unwrap_err();
    assert_eq!(error.to_string(), refused.to_string());
    let steps = json!([{"op": "addTable", "target": {"slideId": slide}, "draft": draft()}]);
    let request: EditRequest =
        serde_json::from_value(json!({"expectVersion": deck.version(), "steps": steps})).unwrap();
    for refusal in [
        deck.validate_edits(&request).unwrap().unwrap_err(),
        deck.apply_edits(&request).unwrap().unwrap_err(),
    ] {
        assert_eq!(refusal.failure.code, EditFailureCode::Unsupported);
        assert_eq!(refusal.failure.message, refused.to_string());
    }
    assert_eq!(deck.snapshot().unwrap(), before);
}

#[test]
fn a_new_table_reaches_a_collaborating_replica() {
    let (left, slide) = open(908);
    let (right, _) = open(909);
    left.add_table(&local(), &slide, &draft()).unwrap();
    left.set_collaborative().unwrap();
    right.set_collaborative().unwrap();
    right
        .apply_update_v1(&left.encode_state_as_update_v1())
        .unwrap();
    let story = last(&right, 0).text_stories[5].id.clone();
    right
        .insert_text(&local(), &story, 0, "7", &TextStyle::default())
        .unwrap();
    left.apply_update_v1(&right.encode_state_as_update_v1())
        .unwrap();
    assert_eq!(left.snapshot().unwrap(), right.snapshot().unwrap());
    assert_eq!(left.save().unwrap(), right.save().unwrap());
    assert_eq!(texts(&last(&left, 0))[5], "7");
}

#[test]
fn batches_add_tables_and_return_their_ids() {
    let (deck, slide) = open(910);
    let before = deck.snapshot().unwrap();
    let steps = json!([
        {"op": "addTable", "target": {"slideId": slide}, "draft": draft()},
        {"op": "setSlideNotes", "target": {"slideId": slide}, "text": "Notes"},
        {"op": "addTable", "target": {"slideId": slide}, "draft":
            {"rect": RECT, "rows": 1, "columns": 1}},
    ]);
    let applied = edit(&deck, steps).unwrap();
    let snapshot = deck.snapshot().unwrap();
    let shapes = &snapshot.slides[0].shapes;
    let new: Vec<_> = shapes[shapes.len() - 2..]
        .iter()
        .map(|shape| (shape.id.clone(), shape.name.clone()))
        .collect();
    let ids: Vec<_> = [0, 2]
        .map(|step| match &applied.receipts[step].target {
            EditTarget::Shape(target) => target.shape_id.clone(),
            other => panic!("not a shape: {other:?}"),
        })
        .into();
    assert_eq!(ids, [new[0].0.clone(), new[1].0.clone()]);
    assert_eq!([&new[0].1, &new[1].1], ["Sales", "Table"]);
    assert_eq!(applied.changed_slides, std::slice::from_ref(&slide));
    assert!(deck.undo());
    assert_eq!(deck.snapshot().unwrap(), before);

    let version = deck.version();
    let refused = edit(
        &deck,
        json!([
            {"op": "setSlideNotes", "target": {"slideId": slide}, "text": "Other"},
            {"op": "addTable", "target": {"slideId": slide}, "draft":
                {"rect": RECT, "rows": 76, "columns": 1}},
        ]),
    )
    .unwrap_err();
    assert_eq!(refused.failure.step_index, Some(1));
    assert!(refused.failure.message.contains("1 to 75 rows"));
    assert_eq!(deck.version(), version);
}

#[test]
fn a_proposal_adds_a_table_and_edits_it_by_reference() {
    let (deck, slide) = open(911);
    let before = deck.snapshot().unwrap();
    let edits: Vec<ProposalEdit> = serde_json::from_value(json!([
        {"type": "addTable", "ref": "sales", "slideId": slide, "draft": draft()},
        {"type": "insertTableRow", "slideId": slide, "shapeId": "@sales", "index": 1,
            "position": "after", "cells": ["South"]},
    ]))
    .unwrap();
    let proposal = deck
        .propose(ProposalRequest {
            agent_id: "agent".into(),
            note: None,
            edits,
        })
        .unwrap();
    assert_eq!(deck.snapshot().unwrap(), before);
    assert!(deck.accept_proposal(&proposal.id, false).unwrap().applied);
    let added = last(&deck, 0);
    assert_eq!(texts(&added)[6], "South");
    let reopened = DeckSession::open(&deck.save().unwrap(), 912).unwrap();
    assert_eq!(texts(&last(&reopened, 0)), texts(&added));
    assert!(deck.undo());
    assert_eq!(deck.snapshot().unwrap(), before);
}

#[test]
fn a_new_table_can_be_resized_duplicated_and_deleted() {
    let (deck, slide) = open(913);
    let before = slide_xml(&deck.save().unwrap(), 1);
    let id = deck.add_table(&local(), &slide, &draft()).unwrap().shape_id;
    let rect = ShapeRect {
        width: 6_000_000,
        ..RECT
    };
    deck.set_shape_rect(&local(), &slide, &id, rect).unwrap();
    let position = TableInsertPosition::Before;
    deck.insert_table_row(&local(), &slide, &id, 1, position, &["West".into()])
        .unwrap();
    deck.duplicate_slide(&local(), &slide, 1).unwrap();
    let copy = last(&deck, 1);
    assert_ne!(copy.id, id);
    deck.insert_text(
        &local(),
        &copy.text_stories[4].id,
        0,
        "Copy",
        &TextStyle::default(),
    )
    .unwrap();
    let reopened = DeckSession::open(&deck.save().unwrap(), 914).unwrap();
    let (original, copied) = (last(&reopened, 0), last(&reopened, 1));
    assert_eq!(original.width, 6_000_000);
    assert_eq!(table(&original).grid.iter().sum::<i64>(), 6_000_000);
    assert_eq!(texts(&original)[3..6], ["West", "", ""]);
    assert_eq!(texts(&copied)[3..6], ["West", "Copy", ""]);

    let copy_slide = deck.snapshot().unwrap().slides[1].id.clone();
    deck.delete_slide(&local(), &copy_slide).unwrap();
    deck.remove_shape(&local(), &slide, &id).unwrap();
    assert_eq!(slide_xml(&deck.save().unwrap(), 1), before);
}

#[test]
fn a_new_slide_can_hold_a_new_table() {
    let (deck, _) = open(915);
    let slide = deck.insert_slide(&local(), 0, None).unwrap().slide_id;
    deck.add_table(&local(), &slide, &draft()).unwrap();
    let reopened = DeckSession::open(&deck.save().unwrap(), 916).unwrap();
    assert_eq!(texts(&last(&reopened, 0))[0], "Region");
}

#[test]
fn refused_tables_leave_the_deck_unchanged() {
    let (deck, slide) = open(917);
    let version = deck.version();
    let cases = [
        TableDraft { rows: 0, ..draft() },
        TableDraft {
            columns: 76,
            ..draft()
        },
        TableDraft { rows: 1, ..draft() },
        TableDraft {
            columns: 2,
            ..draft()
        },
        TableDraft {
            rect: ShapeRect { width: 2, ..RECT },
            ..draft()
        },
        TableDraft {
            cells: vec![vec!["two\nlines".into()]],
            ..draft()
        },
        TableDraft {
            rows: 75,
            columns: 5,
            rect: ShapeRect {
                width: 5_000_000,
                height: 5_000_000,
                ..RECT
            },
            cells: vec![vec!["\u{6587}".repeat(16_000); 5]; 75],
            ..draft()
        },
    ];
    for case in &cases {
        let error = deck.add_table(&local(), &slide, case).unwrap_err();
        assert!(matches!(error, EditError::InvalidTable(_)), "{error}");
    }
    let empty = TableDraft {
        rect: ShapeRect { height: 0, ..RECT },
        ..draft()
    };
    assert!(deck.add_table(&local(), &slide, &empty).is_err());
    assert!(matches!(
        deck.add_table(&local(), "missing", &draft()),
        Err(EditError::SlideNotFound(_))
    ));
    assert_eq!(deck.version(), version);
    assert!(!deck.can_undo());
}

#[test]
fn undo_and_redo_bring_no_new_table_into_a_shared_session() {
    let tables = |deck: &DeckSession| {
        let slides = deck.snapshot().unwrap().slides;
        let shapes = slides.iter().flat_map(|slide| &slide.shapes);
        shapes.filter(|shape| shape.name == "Sales").count()
    };
    type Step = fn(&DeckSession, &str);
    let ways: [(&str, usize, Step); 5] = [
        ("behind an emptied step", 0, |deck, slide| {
            let other = open(922).0;
            let slides = deck.snapshot().unwrap().slides;
            let mut shapes = slides.iter().flat_map(|slide| &slide.shapes);
            let story = shapes.find_map(|shape| shape.text_stories.first()).unwrap();
            let table = deck.add_table(&local(), slide, &draft()).unwrap();
            deck.add_undo_barrier();
            deck.remove_shape(&local(), slide, &table.shape_id).unwrap();
            deck.add_undo_barrier();
            deck.insert_text(&local(), &story.id, 0, "x", &TextStyle::default())
                .unwrap();
            other
                .apply_update_v1(&deck.encode_state_as_update_v1())
                .unwrap();
            other.delete_text(&local(), &story.id, 0, 1).unwrap();
            deck.apply_update_v1(&other.encode_state_as_update_v1())
                .unwrap();
            assert!(deck.undo() && deck.redo());
        }),
        ("taken back", 0, |deck, slide| {
            deck.add_table(&local(), slide, &draft()).unwrap();
            assert!(deck.undo());
        }),
        ("removed", 0, |deck, slide| {
            let table = deck.add_table(&local(), slide, &draft()).unwrap();
            deck.remove_shape(&local(), slide, &table.shape_id).unwrap();
        }),
        ("removed with its slide", 0, |deck, slide| {
            deck.add_table(&local(), slide, &draft()).unwrap();
            deck.delete_slide(&local(), slide).unwrap();
        }),
        ("on a copied slide", 1, |deck, slide| {
            deck.add_table(&local(), slide, &draft()).unwrap();
            deck.duplicate_slide(&local(), slide, 1).unwrap();
            assert!(deck.undo());
        }),
    ];
    for (way, left, step) in ways {
        let (deck, _) = open(921);
        let slide = deck.insert_slide(&local(), 0, None).unwrap().slide_id;
        step(&deck, &slide);
        assert_eq!(tables(&deck), left, "{way}");
        deck.set_collaborative().unwrap();
        while deck.redo() {}
        assert!(tables(&deck) <= left, "{way}, redo");
        while deck.undo() {
            assert!(tables(&deck) <= left, "{way}, undo");
        }
        while deck.redo() {
            assert!(tables(&deck) <= left, "{way}, redo again");
        }
    }
}

#[test]
fn a_shared_session_refuses_to_copy_a_slide_with_a_new_table() {
    let (deck, slide) = open(922);
    deck.add_table(&local(), &slide, &draft()).unwrap();
    let saved = DeckSession::open(&deck.save().unwrap(), 923).unwrap();
    deck.set_collaborative().unwrap();
    let before = deck.snapshot().unwrap();
    let error = deck.duplicate_slide(&local(), &slide, 1).unwrap_err();
    let refused = EditError::CollaborativeStructureOperation;
    assert_eq!(error.to_string(), refused.to_string());
    assert_eq!(deck.snapshot().unwrap(), before);

    saved.set_collaborative().unwrap();
    let slide = saved.snapshot().unwrap().slides[0].id.clone();
    saved.duplicate_slide(&local(), &slide, 1).unwrap();
    assert_eq!(texts(&last(&saved, 1)), texts(&last(&saved, 0)));
}

fn stored_version(deck: &DeckSession) -> f64 {
    let txn = deck.yrs_doc().transact();
    let meta = txn.get_map("pptx:meta").unwrap();
    match meta.get(&txn, "schemaVersion") {
        Some(yrs::Out::Any(yrs::Any::Number(version))) => version,
        other => panic!("{other:?}"),
    }
}

#[test]
fn only_a_deck_with_a_new_table_asks_for_this_release() {
    for batch in [false, true] {
        let (deck, slide) = open(932);
        assert_eq!(stored_version(&deck), 2.5);
        if batch {
            let target = json!({"slideId": slide});
            let steps = json!([{"op": "addTable", "target": target, "draft": draft()}]);
            edit(&deck, steps).unwrap();
        } else {
            deck.add_table(&local(), &slide, &draft()).unwrap();
        }
        assert_eq!(stored_version(&deck), 2.6);
        let saved = DeckSession::open(&deck.save().unwrap(), 933).unwrap();
        assert_eq!(stored_version(&saved), 2.5);
        for step in [DeckSession::undo, DeckSession::redo] {
            assert!(step(&deck));
            assert_eq!(stored_version(&deck), 2.6);
        }
        assert_eq!(texts(&last(&deck, 0)).len(), 6);
    }
}

#[test]
fn a_new_table_takes_no_id_that_is_in_use() {
    let (other, slide) = open(934);
    other.add_table(&local(), &slide, &draft()).unwrap();
    let update = other.encode_state_as_update_v1();
    let rectangle = PresetShapeDraft {
        name: "Box".into(),
        geometry: "rect".into(),
        rect: RECT,
        fill: None,
        text: None,
        style: None,
        text_anchor: None,
    };
    for refusals in 0..30 {
        let deck = open(935).0;
        deck.apply_update_v1(&update).unwrap();
        deck.set_collaborative().unwrap();
        for _ in 0..refusals {
            deck.duplicate_slide(&local(), &slide, 1).unwrap_err();
        }
        deck.add_shape(&local(), &slide, &rectangle).unwrap();
        let state = deck.encode_state_as_update_v1();
        let again = DeckSession::open_from_update_with_source(&state, DECK, 935).unwrap();
        let before = again.snapshot().unwrap().slides[0].shapes.clone();
        again.add_table(&local(), &slide, &draft()).unwrap();
        let after = again.snapshot().unwrap().slides[0].shapes.clone();
        assert_eq!(after[..before.len()], before, "after {refusals} refusals");
        assert_eq!(after.len(), before.len() + 1);
    }
}

#[test]
fn inserted_text_on_a_copied_slide_can_be_split_and_joined() {
    let (deck, slide) = open(924);
    let text_box = ShapeDraft {
        name: "Note".into(),
        rect: RECT,
        text: "Region".into(),
        style: TextStyle::default(),
        text_anchor: None,
        autofit: None,
        text_insets: None,
    };
    deck.add_text_box(&local(), &slide, &text_box).unwrap();
    deck.duplicate_slide(&local(), &slide, 1).unwrap();
    let note = last(&deck, 1).text_stories[0].id.clone();
    deck.add_table(&local(), &slide, &draft()).unwrap();
    deck.duplicate_slide(&local(), &slide, 1).unwrap();
    let cell = last(&deck, 1).text_stories[0].id.clone();
    for story in [note, cell] {
        let text = || {
            let story = deck.story(&story).unwrap();
            let lines = story.paragraphs.iter();
            let runs = lines.map(|line| line.runs.iter().map(|run| run.text.as_str()).collect());
            runs.collect::<Vec<String>>()
        };
        deck.insert_paragraph_break(&local(), &story, 3).unwrap();
        assert_eq!(text(), ["Reg", "ion"]);
        deck.delete_text_joining_paragraphs(&local(), &story, 2, 5)
            .unwrap();
        assert_eq!(text(), ["Reon"]);
        let line = |text: &str| TextParagraphDraft {
            alignment: None,
            bullet: None,
            runs: vec![TextRunDraft {
                text: text.into(),
                style: TextStyle::default(),
            }],
        };
        deck.set_story_paragraphs(&local(), &story, &[line("One"), line("Two")])
            .unwrap();
        assert_eq!(text(), ["One", "Two"]);
    }
    let reopened = DeckSession::open(&deck.save().unwrap(), 925).unwrap();
    assert_eq!(texts(&last(&reopened, 1))[0], "One\nTwo");
}

#[test]
fn the_fullest_new_table_can_be_opened_again() {
    let (deck, slide) = open(926);
    let full = |letters: usize| TableDraft {
        rows: 8,
        columns: 4,
        cells: vec![vec!["&".repeat(letters); 4]; 8],
        ..draft()
    };
    let error = deck.add_table(&local(), &slide, &full(15_626)).unwrap_err();
    assert!(error.to_string().contains("at most 500000"), "{error}");
    deck.add_table(&local(), &slide, &full(15_625)).unwrap();
    let reopened = DeckSession::open(&deck.save().unwrap(), 927).unwrap();
    assert_eq!(texts(&last(&reopened, 0))[31].len(), 15_625);
}

#[test]
fn empty_cells_of_a_new_table_keep_the_look_of_their_row() {
    let (deck, slide) = open(928);
    let id = deck.add_table(&local(), &slide, &draft()).unwrap().shape_id;
    let north = last(&deck, 0).text_stories[3].id.clone();
    let patch = TextStylePatch {
        bold: Some(true),
        font_size_pt: Some(24.0),
        color: Some("#FF0000".into()),
        ..TextStylePatch::default()
    };
    deck.format_text(&local(), &north, 0, 5, &patch).unwrap();
    let after = TableInsertPosition::After;
    deck.insert_table_row(&local(), &slide, &id, 1, after, &[])
        .unwrap();
    let look = |deck: &DeckSession, cell: usize| {
        let slide = deck.snapshot().unwrap().slides[0].id.clone();
        let table = last(deck, 0);
        let story = &table.text_stories[cell].id;
        let shown = deck.story_formatting(&slide, &table.id, story).unwrap();
        let TextRunSnapshot { text, style } = shown.paragraphs[0].runs[0].clone();
        (text, style.bold, style.font_size_pt, style.color)
    };
    let red = |text: &str| {
        let color = Some("#FF0000".to_owned());
        (text.to_owned(), Some(true), Some(24.0), color)
    };
    assert_eq!(look(&deck, 6), red(""));
    assert_ne!(look(&deck, 7).2, Some(24.0));

    let bytes = deck.save().unwrap();
    let reopened = DeckSession::open(&bytes, 929).unwrap();
    let saved = last(&reopened, 0);
    let run = &table(&saved).rows[2].cells[0].text.paragraphs[0].runs[0];
    assert_eq!(run.text, "");
    assert_eq!(run.properties.bold, Some(true));
    assert_eq!(run.properties.font_size_pt, Some(24.0));
    let slide = reopened.snapshot().unwrap().slides[0].id.clone();
    reopened
        .insert_table_row(&local(), &slide, &saved.id, 2, after, &["New".into()])
        .unwrap();
    assert_eq!(look(&reopened, 9), red("New"));
}

#[test]
fn a_new_table_does_not_go_into_a_group() {
    let (deck, slide) = open(932);
    let table = deck.add_table(&local(), &slide, &draft()).unwrap().shape_id;
    let before = deck.snapshot().unwrap();
    let other = before.slides[0].shapes[0].id.clone();
    let error = deck
        .group_shapes(&local(), &slide, &[other, table])
        .unwrap_err();
    assert!(error.to_string().contains("table"), "{error}");
    assert_eq!(deck.snapshot().unwrap(), before);
}

#[test]
fn a_proposal_edit_adds_a_table_by_itself() {
    let (deck, slide) = open(930);
    let edit = ProposalEdit::AddTable {
        reference: None,
        slide_id: slide,
        draft: draft(),
    };
    deck.apply_proposal_edit(&edit).unwrap();
    assert_eq!(texts(&last(&deck, 0))[0], "Region");
}
