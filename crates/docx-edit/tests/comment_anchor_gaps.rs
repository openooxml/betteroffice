//! A comment's anchors are opaque bytes in the comments map, so a replica can integrate a comment
//! before the text its anchors point at. Lowering and undo have to survive that window and pick the
//! comment up once the text arrives.

use std::collections::BTreeMap;

use docx_edit::bridge::{RenderEnv, yrs_doc_to_layout_blocks};
use docx_edit::{EditCtx, EditingDoc, FormatPolicy, Position, ResolvedCommentAnchor, StoryRange};
use serde_json::Value;
use yrs::updates::decoder::Decode;
use yrs::{Any, ClientID, StateVector};

const DATE: &str = "2026-10-17T00:00:00Z";

fn open(state: &[u8], client: u64) -> EditingDoc {
    let doc = EditingDoc::new(client);
    doc.apply_update_v1(state).unwrap();
    doc
}

fn commented_runs(doc: &EditingDoc, env: &RenderEnv) -> Vec<(String, Value)> {
    let blocks = yrs_doc_to_layout_blocks(doc, "body", env).unwrap();
    serde_json::to_value(blocks)
        .unwrap()
        .as_array()
        .unwrap()
        .iter()
        .flat_map(|block| block["runs"].as_array().cloned().unwrap_or_default())
        .filter(|run| run.get("commentIds").is_some())
        .map(|run| {
            let text = run["text"].as_str().unwrap().to_owned();
            (text, run["commentIds"].clone())
        })
        .collect()
}

#[test]
fn a_comment_that_arrives_before_its_anchored_text_lowers_and_resolves_once_the_text_arrives() {
    let origin = EditingDoc::new(300);
    origin
        .create_story("body", "Hello world", "Normal", "left")
        .unwrap();
    let state = origin.encode_state_as_update_v1();
    let (author, typist, late) = (open(&state, 301), open(&state, 302), open(&state, 303));

    let base = typist.encode_state_vector_v1();
    typist
        .insert_text(
            &EditCtx::local("Ada", DATE),
            Position::new("body", 6),
            "brave ",
            FormatPolicy::Inherit,
        )
        .unwrap();
    let typed = typist.encode_diff_v1(&base).unwrap();
    author.apply_update_v1(&typed).unwrap();

    let before = author.encode_state_vector_v1();
    let comment = author
        .add_comment(
            &[StoryRange::new("body", 6, 11)],
            "Ada",
            DATE,
            Any::from("note"),
        )
        .unwrap();
    let commented = author.encode_diff_v1(&before).unwrap();
    let env = RenderEnv {
        numeric_ids: BTreeMap::from([(comment.clone(), 7.0)]),
        ..RenderEnv::default()
    };
    let expected = vec![("brave".to_owned(), serde_json::json!([7.0]))];
    assert_eq!(commented_runs(&author, &env), expected);

    late.apply_update_v1(&commented).unwrap();
    assert_eq!(commented_runs(&late, &env), Vec::new());
    assert_eq!(late.comment_anchors(&comment).unwrap().len(), 1);

    late.apply_update_v1(&typed).unwrap();
    assert_eq!(commented_runs(&late, &env), expected);
    assert_eq!(
        late.resolve_comment(&comment).unwrap(),
        author.resolve_comment(&comment).unwrap()
    );
}

/// Three replicas of "Hello world": of who comments, who types, and who undoes.
fn people() -> [EditingDoc; 3] {
    let origin = EditingDoc::new(300);
    origin
        .create_story("body", "Hello world", "Normal", "left")
        .unwrap();
    let state = origin.encode_state_as_update_v1();
    [301, 302, 303].map(|id| open(&state, id))
}

fn insert(doc: &EditingDoc, at: u32, text: &str) {
    let ctx = EditCtx::local("Ada", DATE);
    doc.insert_text(&ctx, Position::new("body", at), text, FormatPolicy::Inherit)
        .unwrap();
}

fn delete(doc: &EditingDoc, start: u32, end: u32) {
    doc.delete_range(
        &EditCtx::local("Ada", DATE),
        StoryRange::new("body", start, end),
    )
    .unwrap();
}

/// What `edit` adds to `doc`.
fn update(doc: &EditingDoc, edit: impl FnOnce(&EditingDoc)) -> Vec<u8> {
    let before = doc.encode_state_vector_v1();
    edit(doc);
    doc.encode_diff_v1(&before).unwrap()
}

/// Comments on `start..end`: the comment, where it stands, and the update that adds it.
fn comment(
    doc: &EditingDoc,
    start: u32,
    end: u32,
) -> (String, Vec<ResolvedCommentAnchor>, Vec<u8>) {
    let mut id = String::new();
    let added = update(doc, |doc| {
        let range = StoryRange::new("body", start, end);
        id = doc
            .add_comment(&[range], "Ada", DATE, Any::from("note"))
            .unwrap();
    });
    let place = doc.resolve_comment(&id).unwrap();
    (id, place, added)
}

fn shown(doc: &EditingDoc) -> String {
    doc.paragraphs("body").unwrap()[0].text.clone()
}

/// Undoes and redoes on a replica that has a comment but not its text. `typed` is what the replica
/// has of the typist, `positions` how many positions that takes.
fn undoes_before_the_text(typed: &[(u32, &str)], positions: u32) {
    let [author, typist, late] = people();
    for &(at, text) in typed {
        insert(&typist, at, text);
    }
    late.apply_update_v1(&typist.encode_state_as_update_v1())
        .unwrap();
    let state = StateVector::decode_v1(&late.encode_state_vector_v1()).unwrap();
    assert_eq!(state.get(&ClientID::new(302)), positions);
    let missing = update(&typist, |doc| insert(doc, 6, "wide and brave "));
    author
        .apply_update_v1(&typist.encode_state_as_update_v1())
        .unwrap();
    let (brave, place, added) = comment(&author, 15, 20);
    let (held, held_place, _) = comment(&late, 8, 10);

    let mut undo = late.undo_manager();
    let start = shown(&late);
    late.apply_update_v1(&added).unwrap();
    for text in ["?", "!"] {
        insert(&late, late.story_len("body").unwrap() - 1, text);
        undo.add_undo_barrier();
    }
    assert!(undo.undo() && undo.undo());
    assert_eq!(shown(&late), start);
    assert!(undo.redo() && undo.redo());
    assert_eq!(shown(&late), format!("{start}?!"));
    undo.add_undo_barrier();
    delete(&late, 7, 11);
    assert!(undo.undo());
    assert_eq!(late.resolve_comment(&held).unwrap(), held_place);

    late.apply_update_v1(&missing).unwrap();
    assert_eq!(late.resolve_comment(&brave).unwrap(), place);
    delete(&late, 10, 18);
    assert_ne!(late.resolve_comment(&brave).unwrap(), place);
    assert!(undo.undo());
    assert_eq!(late.resolve_comment(&brave).unwrap(), place);
    assert!(undo.undo() && undo.undo());
    assert_eq!(shown(&late), shown(&author));
    assert_eq!(late.resolve_comment(&brave).unwrap(), place);
}

#[test]
fn undo_works_before_the_text_of_an_unknown_author_arrives() {
    undoes_before_the_text(&[], 0);
}

#[test]
fn undo_works_before_the_text_of_an_author_with_one_position_arrives() {
    undoes_before_the_text(&[(11, "s")], 1);
}

#[test]
fn undo_works_before_text_far_behind_the_last_known_position_arrives() {
    undoes_before_the_text(&[(11, "s"), (0, "o")], 2);
}

#[test]
fn undo_keeps_a_comment_on_text_behind_a_gap() {
    let [author, typist, late] = people();
    let mut undo = late.undo_manager();
    let first = update(&typist, |doc| insert(doc, 11, "s"));
    let second = update(&typist, |doc| insert(doc, 6, "wide and brave "));
    author
        .apply_update_v1(&typist.encode_state_as_update_v1())
        .unwrap();
    let (brave, place, added) = comment(&author, 15, 20);
    late.apply_update_v1(&second).unwrap();
    late.apply_update_v1(&added).unwrap();
    assert_eq!(late.resolve_comment(&brave).unwrap(), place);
    for _ in 0..2 {
        delete(&late, 10, 18);
        assert!(undo.undo());
        assert_eq!(late.resolve_comment(&brave).unwrap(), place);
    }
    late.apply_update_v1(&first).unwrap();
    assert_eq!(shown(&late), shown(&author));
    assert_eq!(late.resolve_comment(&brave).unwrap(), place);
}

#[test]
fn undo_keeps_a_comment_on_text_whose_author_has_more_to_come() {
    let [author, typist, late] = people();
    let mut undo = late.undo_manager();
    let first = update(&typist, |doc| insert(doc, 6, "good old "));
    let second = update(&typist, |doc| insert(doc, 15, "wide, brave "));
    author
        .apply_update_v1(&typist.encode_state_as_update_v1())
        .unwrap();
    let (old, old_place, old_added) = comment(&author, 11, 14);
    let (brave, brave_place, brave_added) = comment(&author, 21, 26);
    for arrived in [&first, &old_added, &brave_added] {
        late.apply_update_v1(arrived).unwrap();
    }
    delete(&late, 8, 16);
    assert!(undo.undo());
    assert_eq!(late.resolve_comment(&old).unwrap(), old_place);
    late.apply_update_v1(&second).unwrap();
    assert_eq!(late.resolve_comment(&old).unwrap(), old_place);
    assert_eq!(late.resolve_comment(&brave).unwrap(), brave_place);
}

#[test]
fn undo_remembers_where_a_comment_stood_that_arrived_before_its_text() {
    let [author, typist, late] = people();
    let mut undo = late.undo_manager();
    let typed = update(&typist, |doc| insert(doc, 6, "wide and brave "));
    author.apply_update_v1(&typed).unwrap();
    let (brave, place, added) = comment(&author, 15, 20);
    late.apply_update_v1(&added).unwrap();
    late.apply_update_v1(&typed).unwrap();
    let move_to = |start, end| {
        update(&author, |doc| {
            doc.set_comment_ranges(&brave, &[StoryRange::new("body", start, end)])
                .unwrap()
        })
    };
    late.apply_update_v1(&move_to(0, 5)).unwrap();
    delete(&late, 10, 18);
    assert!(undo.undo());
    late.apply_update_v1(&move_to(15, 20)).unwrap();
    assert_eq!(late.resolve_comment(&brave).unwrap(), place);
}

#[test]
fn undo_remembers_a_place_from_before_its_text_arrived() {
    let [author, typist, late] = people();
    let mut undo = late.undo_manager();
    let typed = update(&typist, |doc| insert(doc, 6, "wide and brave "));
    author.apply_update_v1(&typed).unwrap();
    let (brave, place, added) = comment(&author, 15, 20);
    let move_to = |start, end| {
        update(&author, |doc| {
            doc.set_comment_ranges(&brave, &[StoryRange::new("body", start, end)])
                .unwrap()
        })
    };
    late.apply_update_v1(&added).unwrap();
    insert(&late, 11, "?");
    undo.add_undo_barrier();
    late.apply_update_v1(&move_to(0, 5)).unwrap();
    insert(&late, 12, "!");
    undo.add_undo_barrier();
    late.apply_update_v1(&typed).unwrap();
    delete(&late, 10, 18);
    assert!(undo.undo());
    late.apply_update_v1(&move_to(15, 20)).unwrap();
    assert_eq!(late.resolve_comment(&brave).unwrap(), place);
}
