use std::collections::{BTreeMap, BTreeSet};
use std::sync::atomic::Ordering;

use serde::de::DeserializeOwned;
use serde_json::{Value, json};

use crate::owner_lookup_tests::{SplitMix, table_session};
use crate::{
    CommentFlavor, DeckSession, DeckSnapshot, EditCtx, EditResult, ProposalEdit, ProposalRequest,
    ReadRequest, ShapeSnapshot, StorySnapshot, TableInsertPosition, written_items,
};

const CLIENT: u64 = 71;
const RECT: &str = r#"{"x":0,"y":0,"width":900000,"height":900000}"#;
const CREATED: &str = "2026-10-05T10:00:00Z";

fn draft<T: DeserializeOwned>(value: Value) -> T {
    serde_json::from_value(value).unwrap()
}

fn rect() -> Value {
    serde_json::from_str(RECT).unwrap()
}

fn text_box(text: &str) -> Value {
    json!({"name": "Box", "rect": rect(), "text": text, "style": {}})
}

fn counter(session: &DeckSession) -> u64 {
    session.id_counter.load(Ordering::Relaxed)
}

fn written(session: &DeckSession) -> u64 {
    written_items(&session.doc, session.client_id)
}

fn walk<'a>(shapes: &'a [ShapeSnapshot], visit: &mut impl FnMut(&'a ShapeSnapshot)) {
    for shape in shapes {
        visit(shape);
        walk(&shape.children, visit);
    }
}

/// The counter value an own id was made with.
fn number(id: &str) -> Option<u64> {
    let (_, rest) = id.rsplit_once(&format!(":{CLIENT}:"))?;
    rest.split(':').next()?.parse().ok()
}

/// The ids of the slides, shapes, stories and comments the deck shows, and those this client gave
/// to paragraphs; one that names two things fails.
fn shown_ids(snapshot: &DeckSnapshot, label: &str) -> BTreeSet<String> {
    let mut ids = BTreeSet::new();
    let mut add = |id: &str| assert!(ids.insert(id.to_owned()), "{label}: {id} names two things");
    let own = format!(":{CLIENT}:");
    for slide in &snapshot.slides {
        add(&slide.id);
        walk(&slide.shapes, &mut |shape| {
            add(&shape.id);
            for story in &shape.text_stories {
                add(&story.id);
                for paragraph in &story.paragraphs {
                    if paragraph.id.contains(&own) {
                        add(&paragraph.id);
                    }
                }
            }
        });
    }
    for comment in &snapshot.comments {
        add(&comment.id);
    }
    ids
}

const KINDS: [&str; 46] = [
    "insert_slide",
    "insert_slide_with_placeholders",
    "set_slide_layout",
    "duplicate_slide",
    "delete_slide",
    "move_slide",
    "set_slide_notes",
    "set_slide_background",
    "add_text_box",
    "add_shape",
    "add_line",
    "add_picture",
    "remove_shape",
    "move_shape",
    "resize_shape",
    "set_shape_rect",
    "set_shape_fill",
    "set_shape_stroke",
    "set_shape_adjust",
    "set_shape_rotation",
    "bring_to_front",
    "send_to_back",
    "bring_forward",
    "send_backward",
    "insert_text",
    "delete_text",
    "delete_text_joining_paragraphs",
    "format_text",
    "set_paragraph_alignment",
    "insert_paragraph_break",
    "delete_paragraph_break",
    "set_story_paragraphs",
    "insert_table_row",
    "delete_table_row",
    "insert_table_column",
    "delete_table_column",
    "add_comment",
    "reply_to_comment",
    "set_comment_position",
    "remove_comment",
    "set_comment_flavor",
    "apply_edits",
    "accept_proposal",
    "reject_proposal",
    "undo",
    "redo",
];

/// The edits that always show something under a new id.
const ADDS: [&str; 11] = [
    "insert_slide",
    "insert_slide_with_placeholders",
    "duplicate_slide",
    "add_text_box",
    "add_shape",
    "add_line",
    "add_picture",
    "insert_table_row",
    "insert_table_column",
    "add_comment",
    "reply_to_comment",
];

/// Applies one edit with targets that are sometimes wrong; `None` when the deck has no target.
fn edit(session: &DeckSession, kind: &str, rng: &mut SplitMix) -> Option<Result<(), String>> {
    let snapshot = session.snapshot().unwrap();
    let ctx = EditCtx::local("test");
    let wrong = rng.below(8) == 0;
    let index = rng.below(snapshot.slides.len().max(1));
    let slide = snapshot.slides.get(index)?;
    let slide_id = if wrong && rng.below(2) == 0 {
        "missing"
    } else {
        slide.id.as_str()
    };
    let mut shapes = Vec::new();
    walk(&slide.shapes, &mut |shape| shapes.push(shape));
    let shape = rng.pick(&shapes);
    let top = rng.pick(&slide.shapes.iter().collect::<Vec<_>>());
    let table = shapes.iter().copied().find(|shape| shape.graphic.is_some());
    let story = rng.pick(
        &shapes
            .iter()
            .flat_map(|shape| &shape.text_stories)
            .collect::<Vec<_>>(),
    );
    let layouts = &session.package().layouts;
    let layout = rng.pick(
        &layouts
            .iter()
            .map(|it| it.part_path.as_str())
            .collect::<Vec<_>>(),
    );
    let layout = if wrong { Some("missing") } else { layout };
    let at = |rng: &mut SplitMix, length: u32| {
        rng.below(length as usize + 1 + usize::from(wrong) * 9) as u32
    };
    let count = snapshot.slides.len() as u32;
    let comment = rng.pick(
        &snapshot
            .comments
            .iter()
            .map(|it| it.id.as_str())
            .collect::<Vec<_>>(),
    );
    let done = |result: EditResult<()>| Some(result.map_err(|error| error.to_string()));
    let position = if rng.below(2) == 0 {
        TableInsertPosition::Before
    } else {
        TableInsertPosition::After
    };
    match kind {
        "insert_slide" => done(session.insert_slide(&ctx, at(rng, count), layout).map(drop)),
        "insert_slide_with_placeholders" => {
            done(session.insert_slide_with_placeholders(&ctx, at(rng, count), layout).map(drop))
        }
        "set_slide_layout" => done(session.set_slide_layout(&ctx, slide_id, layout?, &[]).map(drop)),
        "duplicate_slide" => done(session.duplicate_slide(&ctx, slide_id, at(rng, count)).map(drop)),
        "delete_slide" => {
            if count < 2 {
                return None;
            }
            done(session.delete_slide(&ctx, slide_id).map(drop))
        }
        "move_slide" => done(session.move_slide(&ctx, slide_id, at(rng, count - 1)).map(drop)),
        "set_slide_notes" => done(session.set_slide_notes(&ctx, slide_id, "notes").map(drop)),
        "set_slide_background" => done(session.set_slide_background(&ctx, slide_id, None).map(drop)),
        "add_text_box" => done(
            session
                .add_text_box(&ctx, slide_id, &draft(text_box(if wrong { "bad\u{1}" } else { "one\ntwo" })))
                .map(drop),
        ),
        "add_shape" => done(
            session
                .add_shape(&ctx, slide_id, &draft(json!({"name": "Shape", "rect": rect(), "fill": null,
                    "geometry": if wrong { "missing" } else { "ellipse" },
                    "text": (rng.below(2) == 0).then_some("shape text")})))
                .map(drop),
        ),
        "add_line" => done(
            session
                .add_line(&ctx, slide_id, &draft(json!({"from": {"x": 0, "y": 0}, "to": {"x": 90000, "y": 90000},
                    "geometry": wrong.then_some("missing")})))
                .map(drop),
        ),
        "add_picture" => done(
            session
                .add_picture(&ctx, slide_id, &draft(json!({"name": "Picture", "rect": rect(), "mediaBase64": "YWJj",
                    "contentType": if wrong { "image/missing" } else { "image/png" }})))
                .map(drop),
        ),
        "remove_shape" => done(session.remove_shape(&ctx, slide_id, &top?.id).map(drop)),
        "move_shape" => done(session.move_shape(&ctx, slide_id, &top?.id, 5, 7).map(drop)),
        "resize_shape" => done(session.resize_shape(&ctx, slide_id, &top?.id, 90_000, 70_000).map(drop)),
        "set_shape_rect" => done(session.set_shape_rect(&ctx, slide_id, &top?.id, draft(rect())).map(drop)),
        "set_shape_fill" => done(session.set_shape_fill(&ctx, slide_id, &shape?.id, Some("#123456")).map(drop)),
        "set_shape_stroke" => done(
            session.set_shape_stroke(&ctx, slide_id, &shape?.id, &draft(json!({"color": "#654321"}))).map(drop),
        ),
        "set_shape_adjust" => done(
            session.set_shape_adjust(&ctx, slide_id, &shape?.id, &BTreeMap::from([("adj1".into(), 20.0)])).map(drop),
        ),
        "set_shape_rotation" => done(
            session.set_shape_rotation(&ctx, slide_id, &shape?.id, if wrong { f64::NAN } else { 30.0 }).map(drop),
        ),
        "bring_to_front" => done(session.bring_to_front(&ctx, slide_id, &top?.id).map(drop)),
        "send_to_back" => done(session.send_to_back(&ctx, slide_id, &top?.id).map(drop)),
        "bring_forward" => done(session.bring_forward(&ctx, slide_id, &top?.id).map(drop)),
        "send_backward" => done(session.send_backward(&ctx, slide_id, &top?.id).map(drop)),
        "insert_text" => {
            let story = story?;
            done(session.insert_text(&ctx, &story.id, at(rng, story.length - 1), "typed", &Default::default()).map(drop))
        }
        "delete_text" | "delete_text_joining_paragraphs" | "format_text" | "set_paragraph_alignment" => {
            let story = story?;
            let ends = [at(rng, story.length - 1), at(rng, story.length - 1)];
            let (start, end) = (ends[0].min(ends[1]), ends[0].max(ends[1]));
            done(match kind {
                "delete_text" => session.delete_text(&ctx, &story.id, start, end).map(drop),
                "format_text" => session
                    .format_text(&ctx, &story.id, start, end, &draft(json!({"bold": true})))
                    .map(drop),
                "set_paragraph_alignment" => session
                    .set_paragraph_alignment(&ctx, &story.id, start, end, Some("ctr"))
                    .map(drop),
                _ => session.delete_text_joining_paragraphs(&ctx, &story.id, start, end).map(drop),
            })
        }
        "insert_paragraph_break" => {
            let story = story?;
            done(session.insert_paragraph_break(&ctx, &story.id, at(rng, story.length - 1)).map(drop))
        }
        "delete_paragraph_break" => {
            let split = |it: &&&StorySnapshot| it.paragraphs.len() > 1;
            let stories = shapes.iter().flat_map(|shape| &shape.text_stories);
            let story = rng.pick(&stories.collect::<Vec<_>>().iter().filter(split).copied().collect::<Vec<_>>())?;
            let mut ends = Vec::new();
            for paragraph in &story.paragraphs {
                let length: usize = paragraph.runs.iter().map(|run| run.text.encode_utf16().count()).sum();
                ends.push(ends.last().map_or(0, |end| end + 1) + length as u32);
            }
            ends.pop();
            let index = rng.pick(&ends)? + u32::from(wrong);
            done(session.delete_paragraph_break(&ctx, &story.id, index).map(drop))
        }
        "set_story_paragraphs" => done(
            session
                .set_story_paragraphs(&ctx, &story?.id, &draft::<Vec<_>>(json!([
                    {"alignment": null, "runs": [{"text": "first"}]}, {"alignment": null, "runs": [{"text": "second"}]},
                    {"alignment": null, "runs": []},
                ])))
                .map(drop),
        ),
        "insert_table_row" => {
            done(session.insert_table_row(&ctx, slide_id, &table?.id, at(rng, 0), position, &["cell".into()]).map(drop))
        }
        "insert_table_column" => {
            done(session.insert_table_column(&ctx, slide_id, &table?.id, at(rng, 0), position, &[]).map(drop))
        }
        "delete_table_row" => done(session.delete_table_row(&ctx, slide_id, &table?.id, at(rng, 0)).map(drop)),
        "delete_table_column" => done(session.delete_table_column(&ctx, slide_id, &table?.id, at(rng, 0)).map(drop)),
        "add_comment" => {
            done(session.add_comment(&ctx, slide_id, "Human", "H", if wrong { "" } else { "text" }, CREATED, 0, 0).map(drop))
        }
        "reply_to_comment" => {
            done(session.reply_to_comment(&ctx, comment?, "Human", "H", "reply", CREATED).map(drop))
        }
        "set_comment_position" => done(session.set_comment_position(&ctx, comment?, 5, 5).map(drop)),
        "remove_comment" => done(session.remove_comment(&ctx, comment?).map(drop)),
        "set_comment_flavor" => done(session.set_comment_flavor(&ctx, CommentFlavor::Modern).map(drop)),
        "apply_edits" => {
            let read = session.read_content(&ReadRequest::default()).unwrap().unwrap();
            let target = rng.pick(&read.stories.iter().collect::<Vec<_>>())?;
            let text = json!({"kind": "range", "slideId": target.slide_id, "shapeId": target.shape_id,
                "storyId": target.story_id, "start": 0, "end": 0});
            let request = draft(json!({"expectVersion": session.version(), "steps": [
                {"op": "insertText", "at": "start", "text": if wrong { "two\nlines" } else { "batch" }, "target": text},
                {"op": "setSlideNotes", "target": {"slideId": slide_id}, "text": "batch"},
            ]}));
            match session.apply_edits(&request) {
                Ok(Ok(_)) => Some(Ok(())),
                Ok(Err(refusal)) => Some(Err(format!("{refusal:?}"))),
                Err(error) => Some(Err(error.to_string())),
            }
        }
        "accept_proposal" | "reject_proposal" => {
            let after = json!(slide.id);
            let edits: Vec<Value> = vec![
                json!({"type": "addTextBox", "slideId": slide.id, "draft": text_box("proposed\nbox")}),
                json!({"type": "duplicateSlide", "slideId": slide.id}),
                json!({"type": "insertSlide", "afterSlideId": after, "layoutPartPath": layouts.first().map(|it| &it.part_path)}),
                json!({"type": "addPicture", "slideId": slide.id, "draft":
                    {"name": "Picture", "rect": rect(), "mediaBase64": "YWJj", "contentType": "image/png"}}),
            ];
            let mut chosen: Vec<ProposalEdit> = (0..1 + rng.below(3)).map(|_| draft(rng.pick(&edits).unwrap())).collect();
            if let Some(table) = table {
                chosen.push(draft(json!({"type": "insertTableRow", "slideId": slide.id, "shapeId": table.id,
                    "index": 0, "position": "after"})));
            }
            if let Some(story) = story {
                chosen.push(draft(json!({"type": "replaceText", "storyId": story.id, "start": 0, "end": 0,
                    "text": "proposed\nlines"})));
            }
            let request = ProposalRequest { agent_id: "agent".into(), note: None, edits: chosen };
            let proposal = match session.propose(request) {
                Ok(proposal) => proposal,
                Err(error) => return Some(Err(error.to_string())),
            };
            if kind == "reject_proposal" {
                return session.reject_proposal(&proposal.id).then_some(Ok(()));
            }
            Some(session.accept_proposal(&proposal.id, true).map(drop).map_err(|error| error.to_string()))
        }
        "undo" => session.undo().then_some(Ok(())),
        "redo" => session.redo().then_some(Ok(())),
        _ => unreachable!("{kind}"),
    }
}

fn setting(name: &str, default: u64) -> u64 {
    std::env::var(name).map_or(default, |value| value.parse().unwrap())
}

/// An agent's attempt that is taken back, as `Presentation::replace_session` does it.
fn roll_back(session: &mut DeckSession, rng: &mut SplitMix) {
    let earlier = session.fork().unwrap();
    for _ in 0..1 + rng.below(3) {
        edit(session, rng.pick(&KINDS[..KINDS.len() - 2]).unwrap(), rng);
    }
    let next = earlier.fork().unwrap();
    next.reserve_ids(session);
    *session = next;
}

#[test]
fn ids_stay_unique_when_a_deck_is_reopened_between_random_edits() {
    let (first, sequences) = (
        setting("PPTX_IDS_SEED", 1),
        setting("PPTX_IDS_SEQUENCES", 12),
    );
    let source = table_session(70);
    source
        .insert_slide(&EditCtx::local("test"), 1, None)
        .unwrap();
    let seed_state = source.encode_state_as_update_v1();
    let mut applied = BTreeSet::new();
    let (mut reopenings, mut taken_back, mut shown) = (0, 0, 0);
    let mut seed = first;
    // Goes on until every kind of edit was applied.
    while seed < first + sequences || applied.len() < KINDS.len() {
        assert!(seed < first + sequences + 500, "a kind is never applied");
        let mut rng = SplitMix(seed);
        let mut session = DeckSession::open_from_update(&seed_state, CLIENT).unwrap();
        let mut before = shown_ids(&session.snapshot().unwrap(), "seed");
        let mut ever = before.clone();
        let mut undone = false;
        for step in 0..40 {
            let label = format!("seed {seed} step {step}");
            match rng.below(14) {
                0 => {
                    let stored = session.encode_state_as_update_v1();
                    let expected = session.snapshot().unwrap();
                    session = if rng.below(2) == 0 {
                        DeckSession::open_from_update(&stored, CLIENT).unwrap()
                    } else {
                        let session = DeckSession::open_from_update(&seed_state, CLIENT).unwrap();
                        session.apply_update_v1(&stored).unwrap();
                        session
                    };
                    assert_eq!(session.snapshot().unwrap(), expected, "{label}: reopened");
                    assert!(counter(&session) >= written(&session), "{label}: reopened");
                    reopenings += 1;
                    continue;
                }
                1 if rng.below(3) == 0 => {
                    roll_back(&mut session, &mut rng);
                    assert!(
                        counter(&session) <= written(&session),
                        "{label}: taken back"
                    );
                    taken_back += 1;
                    before = shown_ids(&session.snapshot().unwrap(), &label);
                    continue;
                }
                _ => {}
            }
            let kind = if undone && rng.below(2) == 0 {
                "redo"
            } else {
                rng.pick(&KINDS).unwrap()
            };
            let start = counter(&session);
            let Some(result) = edit(&session, kind, &mut rng) else {
                continue;
            };
            undone = kind == "undo";
            if result.is_ok() {
                applied.insert(kind);
            }
            assert!(counter(&session) <= written(&session), "{label} {kind}");
            let now = shown_ids(&session.snapshot().unwrap(), &format!("{label} {kind}"));
            for id in now.difference(&before) {
                shown += 1;
                // Undo, and the end of a paragraph join, show an earlier id again.
                let given = number(id).is_some_and(|number| number >= start);
                assert!(
                    ever.insert(id.clone()) || !given,
                    "{label} {kind}: {id} was given out before"
                );
            }
            assert!(
                result.is_err() || !ADDS.contains(&kind) || now.len() > before.len(),
                "{label} {kind}: nothing was added"
            );
            before = now;
        }
        let last = session.snapshot().unwrap();
        assert_eq!(reopened(&session).snapshot().unwrap(), last, "seed {seed}");
        seed += 1;
    }
    if std::env::var_os("PPTX_IDS_SEQUENCES").is_some() {
        println!(
            "IDS sequences {} reopened {reopenings} taken back {taken_back} new ids {shown}",
            seed - first
        );
    }
}

fn reopened(session: &DeckSession) -> DeckSession {
    DeckSession::open_from_update(&session.encode_state_as_update_v1(), CLIENT).unwrap()
}

fn added_box(session: &DeckSession, text: &str) -> String {
    let slide = session.slide_ids().unwrap().remove(0);
    let ctx = EditCtx::local("test");
    let receipt = session.add_text_box(&ctx, &slide, &draft(text_box(text)));
    receipt.unwrap().shape_id
}

fn added_comment(session: &DeckSession) -> String {
    let slide = session.slide_ids().unwrap().remove(0);
    let ctx = EditCtx::local("test");
    let receipt = session.add_comment(&ctx, &slide, "Human", "H", "text", CREATED, 0, 0);
    receipt.unwrap().comment_id
}

/// A shown, a removed and an undone shape, all made by `session`.
fn given_shapes(session: &DeckSession) -> [String; 3] {
    let ctx = EditCtx::local("test");
    let slide = session.slide_ids().unwrap().remove(0);
    let shown = added_box(session, "shown");
    let removed = added_box(session, "removed");
    session.remove_shape(&ctx, &slide, &removed).unwrap();
    session.add_undo_barrier();
    let undone = added_box(session, "undone");
    assert!(session.undo());
    [shown, removed, undone]
}

/// The comments shift the numbers: `given_shapes` used six, and one of these starts meets each.
fn assert_gives_none_again(open: impl Fn() -> DeckSession, given: &[String]) {
    for comments in 0..6 {
        let session = open();
        let before = session.snapshot().unwrap();
        for _ in 0..comments {
            added_comment(&session);
        }
        for _ in 0..6 {
            let added = added_box(&session, "later");
            assert!(!given.contains(&added), "{added} was given out before");
        }
        let kept = before.slides[0].shapes.len();
        let after = session.snapshot().unwrap();
        assert_eq!(after.slides[0].shapes[..kept], before.slides[0].shapes);
    }
}

#[test]
fn a_reopened_deck_gives_out_no_shape_id_a_second_time() {
    let first = reopened(&table_session(70));
    let given = given_shapes(&first);
    assert_gives_none_again(|| reopened(&first), &given);
}

#[test]
fn own_edits_that_arrive_later_keep_their_ids() {
    let stored = table_session(70);
    let first = reopened(&stored);
    let given = given_shapes(&first);
    let update = first.encode_state_as_update_v1();
    let open = || {
        let second = reopened(&stored);
        second.apply_update_v1(&update).unwrap();
        second
    };
    assert_gives_none_again(open, &given);
}

#[test]
fn a_table_edited_before_and_after_reopening_opens_again() {
    let insert_row = |session: &DeckSession, text: &str| {
        let slide = session.snapshot().unwrap().slides.remove(0);
        let table = slide.shapes.iter().find(|it| it.graphic.is_some());
        session
            .insert_table_row(
                &EditCtx::local("test"),
                &slide.id,
                &table.unwrap().id,
                0,
                TableInsertPosition::After,
                &[text.to_owned()],
            )
            .unwrap();
    };
    let first = reopened(&table_session(70));
    insert_row(&first, "first");
    let second = reopened(&first);
    insert_row(&second, "second");
    let shown = second.snapshot().unwrap();
    let texts: Vec<_> = shown.slides[0]
        .shapes
        .iter()
        .flat_map(|shape| &shape.text_stories)
        .map(|story| story.plain_text())
        .collect();
    for text in ["first", "second"] {
        assert!(texts.iter().any(|it| it.starts_with(text)), "{texts:?}");
    }
    assert_eq!(reopened(&second).snapshot().unwrap(), shown);
}

#[test]
fn an_id_that_names_something_is_skipped() {
    for kind in ADDS {
        let session = reopened(&table_session(70));
        added_comment(&session);
        let start = counter(&session);
        let mut rng = SplitMix(1);
        let mut shown = shown_ids(&session.snapshot().unwrap(), kind).len();
        for _ in 0..2 {
            let added = (0..100).any(|_| {
                session.id_counter.store(start, Ordering::Relaxed);
                matches!(edit(&session, kind, &mut rng), Some(Ok(())))
            });
            assert!(added, "{kind} is always refused");
            let now = shown_ids(&session.snapshot().unwrap(), kind).len();
            assert!(now > shown, "{kind}: nothing was added");
            shown = now;
        }
        let last = session.snapshot().unwrap();
        assert_eq!(reopened(&session).snapshot().unwrap(), last, "{kind}");
    }
}

#[test]
fn table_edits_stay_apart_when_a_number_comes_again() {
    let session = reopened(&table_session(70));
    let ctx = EditCtx::local("test");
    let first = session.slide_ids().unwrap().remove(0);
    let second = session.duplicate_slide(&ctx, &first, 1).unwrap().slide_id;
    let start = counter(&session);
    let insert_row = |slide_id: &str, text: &str| {
        session.id_counter.store(start, Ordering::Relaxed);
        let slides = session.snapshot().unwrap().slides;
        let slide = slides.iter().find(|it| it.id == slide_id).unwrap();
        let table = slide.shapes.iter().find(|it| it.graphic.is_some());
        let (after, cells) = (TableInsertPosition::After, [text.to_owned()]);
        session
            .insert_table_row(&ctx, slide_id, &table.unwrap().id, 0, after, &cells)
            .unwrap();
    };
    insert_row(&first, "first");
    let before = session.snapshot().unwrap().slides.remove(0);
    insert_row(&second, "second");
    assert_eq!(session.snapshot().unwrap().slides.remove(0), before);

    let table = before.shapes.iter().find(|it| it.graphic.is_some());
    let table = &table.unwrap().id;
    let start = counter(&session);
    for edits in [2, 3] {
        session.id_counter.store(start, Ordering::Relaxed);
        session.delete_table_row(&ctx, &first, table, 0).unwrap();
        let log = crate::table::edit_log(&session.doc, table);
        assert_eq!(log.edits.len(), edits);
    }
}

#[test]
fn a_join_keeps_the_one_before_it_when_a_number_comes_again() {
    let session = reopened(&table_session(70));
    let ctx = EditCtx::local("test");
    let story = format!("story:{}:0", added_box(&session, "box"));
    let paragraphs: Vec<_> = draft(json!([
        {"alignment": "ctr", "runs": [{"text": "a"}]},
        {"alignment": "r", "runs": [{"text": "b"}]},
        {"alignment": "l", "runs": [{"text": "c"}]},
    ]));
    session
        .set_story_paragraphs(&ctx, &story, &paragraphs)
        .unwrap();
    let start = counter(&session);
    for paragraph_break in [3, 1] {
        session.id_counter.store(start, Ordering::Relaxed);
        session
            .delete_paragraph_break(&ctx, &story, paragraph_break)
            .unwrap();
    }
    let paragraphs = session.story(&story).unwrap().paragraphs;
    assert_eq!(paragraphs.len(), 1);
    assert_eq!(paragraphs[0].alignment.as_deref(), Some("ctr"));
}

/// `session` after an attempt that took `ids` ids and was taken back.
fn after_an_attempt(session: &DeckSession, ids: u64) -> DeckSession {
    let attempt = session.fork().unwrap();
    attempt.id_counter.fetch_add(ids, Ordering::Relaxed);
    let next = session.fork().unwrap();
    next.reserve_ids(&attempt);
    next
}

#[test]
fn a_deck_taken_back_shows_saves_and_undoes_as_before() {
    let session = table_session(CLIENT);
    let opened = session.snapshot().unwrap();
    added_box(&session, "box");
    let next = after_an_attempt(&session, 1000);
    assert!(counter(&next) >= 1000);
    assert!(counter(&next) <= written(&next));

    let shown = session.snapshot().unwrap();
    assert_eq!(next.snapshot().unwrap(), shown);
    assert_eq!(next.save().unwrap(), session.save().unwrap());

    let stored = session.encode_state_as_update_v1();
    let grown = next.encode_state_as_update_v1().len() - stored.len();
    assert!(grown < 32, "{grown} bytes");
    let peer = DeckSession::open_from_update(&stored, 72).unwrap();
    let update = next.encode_diff_v1(&peer.encode_state_vector_v1()).unwrap();
    assert_eq!(peer.apply_update_v1(&update).unwrap(), shown);

    assert!(next.undo());
    assert_eq!(next.snapshot().unwrap(), opened);
    assert!(!next.undo());
    assert!(next.redo());
    assert_eq!(next.snapshot().unwrap(), shown);
}

#[test]
fn a_reply_does_not_move_to_a_later_comment() {
    let ctx = EditCtx::local("test");
    // A comment writes ten items: without the spent clock, the deck counts on from its number.
    let session = after_an_attempt(&reopened(&table_session(70)), 10);
    let root = added_comment(&session);
    let peer = DeckSession::open_from_update(&session.encode_state_as_update_v1(), 72).unwrap();
    let reply = peer.reply_to_comment(&ctx, &root, "Human", "H", "reply", CREATED);
    let reply = reply.unwrap().comment_id;
    session.remove_comment(&ctx, &root).unwrap();
    session
        .apply_update_v1(&peer.encode_state_as_update_v1())
        .unwrap();
    let later = reopened(&session);
    for _ in 0..20 {
        assert_ne!(added_comment(&later), root);
    }
    let comments = later.snapshot().unwrap().comments;
    let reply = comments.iter().find(|it| it.id == reply).unwrap();
    assert_eq!(reply.parent_id, None);
}

#[test]
fn a_client_that_wrote_nothing_starts_at_zero() {
    let stored = include_bytes!("../tests/fixtures/deck-schema-v2.update.bin");
    let session = DeckSession::open_from_update(stored, CLIENT).unwrap();
    assert!(written(&session) > 0, "the migration writes");
    assert_eq!(counter(&session), 0);
}
