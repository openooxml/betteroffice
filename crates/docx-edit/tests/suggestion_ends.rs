//! An edit inside a suggestion never leaves the suggestion on the text behind it, also when
//! somebody else accepts or rejects it before they hear of the edit.

use docx_edit::*;
use yrs::Any;

const DATE: &str = "2026-12-27T00:00:00Z";
/// Every suggested keystroke has a time of its own.
const LATER: &str = "2026-12-27T00:00:00.137Z";
const STAMPS: [&str; 2] = ["ins", "del"];
/// What stands right behind the suggestion.
const BEHIND: &str = "\u{1F600}h";

#[derive(Clone, Copy, Debug, PartialEq)]
enum Suggestion {
    Deletion,
    Insertion,
}

/// yrs puts what several people write in one place in the order of their numbers.
const CLIENTS: [[u64; 3]; 2] = [[201, 202, 203], [203, 202, 201]];

const SUGGESTIONS: [Suggestion; 2] = [Suggestion::Deletion, Suggestion::Insertion];

fn ctx(author: &str) -> EditCtx {
    EditCtx::local(author, DATE)
}

fn range(start: u32, end: u32) -> StoryRange {
    StoryRange::new("body", start, end)
}

fn at(index: u32) -> Position {
    Position::new("body", index)
}

fn italic() -> InlineFormatDelta {
    InlineFormatDelta {
        italic: Patch::Set(true),
        ..InlineFormatDelta::default()
    }
}

fn send(from: &EditingDoc, to: &EditingDoc) {
    to.apply_update_v1(&from.encode_state_as_update_v1())
        .unwrap();
}

fn settle(docs: &[EditingDoc]) {
    for _ in 0..3 {
        for from in docs {
            for to in docs {
                send(from, to);
            }
        }
    }
}

/// Replicas of a document in which Cara suggests something about `bcdefg`, and the suggestion.
fn suggested(suggestion: Suggestion, clients: [u64; 3]) -> ([EditingDoc; 3], ChangeTarget) {
    let origin = EditingDoc::new(100);
    let cara = ctx("Cara").suggesting();
    let text = match suggestion {
        Suggestion::Insertion => format!("a{BEHIND}Last line"),
        _ => format!("abcdefg{BEHIND}Last line"),
    };
    origin
        .create_story("body", &text, "Normal", "left")
        .unwrap();
    let last = text.encode_utf16().count() as u32 - 9;
    origin
        .split_paragraph(&ctx("Cara"), at(last), None)
        .unwrap();
    let receipt = match suggestion {
        Suggestion::Deletion => origin.delete_range(&cara, range(1, 7)).unwrap(),
        Suggestion::Insertion => origin
            .insert_text(&cara, at(1), "bcdefg", FormatPolicy::Inherit)
            .unwrap(),
    };
    let id = receipt.revision_ids[0].clone();
    let docs = clients.map(EditingDoc::new);
    for doc in &docs {
        send(&origin, doc);
    }
    (docs, ChangeTarget::Revision(id))
}

fn decide(doc: &EditingDoc, target: &ChangeTarget, accept: bool) {
    let bob = ctx("Bob");
    if accept {
        doc.accept_change(&bob, target).unwrap();
    } else {
        doc.reject_change(&bob, target).unwrap();
    }
}

fn text(doc: &EditingDoc) -> String {
    let segments = doc.story_segments("body").unwrap();
    segments
        .iter()
        .filter_map(|segment| match &segment.content {
            SegmentContent::Text(text) => Some(text.as_str()),
            _ => None,
        })
        .collect()
}

/// The attributes of a suggestion on the text from `BEHIND` to the end, paragraph marks included.
fn suggested_behind(doc: &EditingDoc) -> Vec<String> {
    let segments = doc.story_segments("body").unwrap();
    let behind = |segment: &StorySegment| matches!(&segment.content, SegmentContent::Text(text) if text.contains('\u{1F600}'));
    let first = segments.iter().position(behind).unwrap();
    segments[first..]
        .iter()
        .flat_map(|segment| &segment.attributes)
        .filter(|(key, value)| STAMPS.contains(&key.as_str()) && **value != Any::Null)
        .map(|(key, value)| format!("{key} {value}"))
        .collect()
}

type Edit = (&'static str, fn(&EditingDoc));

const EDITS: [Edit; 18] = [
    ("a letter", |doc| {
        doc.insert_text(&ctx("Alice"), at(3), "X", FormatPolicy::Inherit)
            .unwrap();
    }),
    ("two letters apart", |doc| {
        doc.insert_text(&ctx("Alice"), at(5), "Y", FormatPolicy::Inherit)
            .unwrap();
        doc.insert_text(&ctx("Alice"), at(3), "X", FormatPolicy::Inherit)
            .unwrap();
    }),
    ("a suggested letter", |doc| {
        let alice = ctx("Alice").suggesting();
        doc.insert_text(&alice, at(3), "X", FormatPolicy::Inherit)
            .unwrap();
    }),
    ("a paragraph mark", |doc| {
        doc.split_paragraph(&ctx("Alice"), at(3), None).unwrap();
    }),
    ("a suggested paragraph mark", |doc| {
        doc.split_paragraph(&ctx("Alice").suggesting(), at(3), None)
            .unwrap();
    }),
    ("a line break", |doc| {
        doc.insert_hard_break(&ctx("Alice"), at(3)).unwrap();
    }),
    ("a tab", |doc| {
        doc.insert_tab(&ctx("Alice"), at(3)).unwrap();
    }),
    ("a page break", |doc| {
        doc.insert_embed(&ctx("Alice"), at(3), "pageBreak", Vec::new())
            .unwrap();
    }),
    ("a table", |doc| {
        doc.insert_table(&ctx("Alice"), at(3), 1, 2).unwrap();
    }),
    ("another letter", |doc| {
        doc.replace_range(&ctx("Alice"), range(3, 4), "X").unwrap();
    }),
    ("another letter suggested", |doc| {
        doc.replace_range(&ctx("Alice").suggesting(), range(3, 4), "X")
            .unwrap();
    }),
    ("a raw insertion", |doc| {
        let insert = RawOp::Insert {
            index: 3,
            text: "X".into(),
            attrs: Default::default(),
        };
        doc.apply_raw_ops("body", vec![insert], &ctx("Alice"))
            .unwrap();
    }),
    ("a part accepted", |doc| {
        doc.accept_change(&ctx("Alice"), &ChangeTarget::Range(range(3, 4)))
            .unwrap();
    }),
    ("a part rejected", |doc| {
        doc.reject_change(&ctx("Alice"), &ChangeTarget::Range(range(3, 4)))
            .unwrap();
    }),
    ("the author types on", |doc| {
        let cara = EditCtx::local("Cara", LATER).suggesting();
        doc.insert_text(&cara, at(7), "X", FormatPolicy::Inherit)
            .unwrap();
        doc.insert_text(&cara, at(8), "Y", FormatPolicy::Inherit)
            .unwrap();
    }),
    ("the author types on inside", |doc| {
        let cara = EditCtx::local("Cara", LATER).suggesting();
        doc.insert_text(&cara, at(3), "X", FormatPolicy::Inherit)
            .unwrap();
    }),
    ("the author deletes on", |doc| {
        let cara = EditCtx::local("Cara", LATER).suggesting();
        doc.delete_range(&cara, range(0, 1)).unwrap();
    }),
    ("suggestions beside and inside", |doc| {
        let alice = ctx("Alice").suggesting();
        doc.format_range(&alice, range(3, 4), &italic()).unwrap();
        doc.delete_range(&alice, range(0, 1)).unwrap();
    }),
];

#[test]
fn an_edit_inside_a_suggestion_decided_meanwhile_leaves_the_text_behind_alone() {
    for suggestion in SUGGESTIONS {
        for accept in [true, false] {
            for (name, edit) in EDITS {
                for (third_hears_the_decision_first, clients) in
                    [(false, CLIENTS[0]), (true, CLIENTS[0]), (false, CLIENTS[1])]
                {
                    let case = format!("{suggestion:?}, accepted {accept}, {name}");
                    let (docs, target) = suggested(suggestion, clients);
                    let [alice, bob, other] = &docs;
                    edit(alice);
                    decide(bob, &target, accept);
                    if third_hears_the_decision_first {
                        send(bob, other);
                        send(other, alice);
                    }
                    settle(&docs);
                    for doc in &docs {
                        assert_eq!(suggested_behind(doc), Vec::<String>::new(), "{case}");
                        assert_eq!(
                            doc.story_segments("body").unwrap(),
                            alice.story_segments("body").unwrap(),
                            "{case}"
                        );
                    }
                    // Deciding what is left takes nothing that nobody suggested to remove.
                    for accept in [true, false] {
                        let copy = EditingDoc::new(300);
                        send(alice, &copy);
                        for change in copy.list_changes("body").unwrap() {
                            let target = ChangeTarget::Revision(change.revision_id);
                            let _ = if accept {
                                copy.accept_change(&ctx("Bob"), &target)
                            } else {
                                copy.reject_change(&ctx("Bob"), &target)
                            };
                        }
                        let left = text(&copy);
                        assert!(left.ends_with("hLast line"), "{case}: {left}");
                    }
                }
            }
        }
    }
}

/// The text of the first paragraph, what is suggested in brackets.
fn first_line(doc: &EditingDoc) -> String {
    let mut line = String::new();
    for segment in doc.story_segments("body").unwrap() {
        let SegmentContent::Text(text) = &segment.content else {
            break;
        };
        let stamps = STAMPS.iter().filter_map(|key| segment.attributes.get(*key));
        if stamps.clone().any(|stamp| *stamp != Any::Null) {
            line = format!("{line}[{text}]").replace("][", "");
        } else {
            line.push_str(text);
        }
    }
    line
}

#[test]
fn what_others_write_right_behind_meanwhile_stays_as_they_wrote_it() {
    for clients in CLIENTS {
        for suggestion in SUGGESTIONS {
            for author in [None, Some("Cara"), Some("Dora")] {
                let (docs, _) = suggested(suggestion, clients);
                let [alice, _, other] = &docs;
                alice
                    .insert_text(&ctx("Alice"), at(3), "X", FormatPolicy::Inherit)
                    .unwrap();
                let writes = match author {
                    None => ctx("Dora"),
                    Some(author) => EditCtx::local(author, LATER).suggesting(),
                };
                other
                    .insert_text(&writes, at(7), "YZ", FormatPolicy::Inherit)
                    .unwrap();
                settle(&docs);
                let written = if author.is_some() { "[YZ]" } else { "YZ" };
                let line = format!("a[bc]X[defg]{written}{BEHIND}").replace("][", "");
                for doc in &docs {
                    assert_eq!(
                        first_line(doc),
                        line,
                        "{suggestion:?} {author:?} {clients:?}"
                    );
                }
            }
        }
    }
}

#[test]
fn deciding_the_second_part_of_a_suggestion_leaves_the_first_part_its_end() {
    for clients in CLIENTS {
        for accept in [true, false] {
            let origin = EditingDoc::new(100);
            let author = ctx("Cara").suggesting();
            origin
                .create_story("body", "abcdefgh", "Normal", "left")
                .unwrap();
            origin.delete_range(&author, range(1, 6)).unwrap();
            origin
                .reject_change(&ctx("Cara"), &ChangeTarget::Range(range(3, 4)))
                .unwrap();
            let stamps: Vec<Any> = origin
                .story_segments("body")
                .unwrap()
                .iter()
                .filter_map(|segment| segment.attributes.get("del").cloned())
                .filter(|stamp| *stamp != Any::Null)
                .collect();
            assert!(stamps.len() == 2 && stamps[0] == stamps[1], "{stamps:?}");
            let docs = clients.map(EditingDoc::new);
            for doc in &docs {
                send(&origin, doc);
            }
            let [alice, bob, _] = &docs;
            alice
                .insert_text(&ctx("Alice"), at(2), "X", FormatPolicy::Inherit)
                .unwrap();
            decide(bob, &ChangeTarget::Range(range(4, 6)), accept);
            settle(&docs);
            let line = if accept {
                "a[b]X[c]dgh"
            } else {
                "a[b]X[c]defgh"
            };
            for doc in &docs {
                assert_eq!(first_line(doc), line, "{clients:?}");
            }
        }
    }
}

#[test]
fn a_letter_taken_back_after_the_decision_leaves_nothing_behind() {
    for suggestion in SUGGESTIONS {
        for accept in [true, false] {
            for clients in CLIENTS {
                let case = format!("{suggestion:?} {accept} {clients:?}");
                let (docs, target) = suggested(suggestion, clients);
                let [alice, bob, _] = &docs;
                let before = alice.story_segments("body").unwrap();
                let mut undo = alice.undo_manager();
                alice
                    .insert_text(&ctx("Alice"), at(3), "X", FormatPolicy::Inherit)
                    .unwrap();
                let after = alice.story_segments("body").unwrap();
                assert!(undo.undo());
                assert_eq!(alice.story_segments("body").unwrap(), before, "{case}");
                assert!(undo.redo());
                assert_eq!(alice.story_segments("body").unwrap(), after, "{case}");
                decide(bob, &target, accept);
                settle(&docs);
                let decided = text(alice);
                assert!(undo.undo());
                settle(&docs);
                for doc in &docs {
                    assert_eq!(text(doc), decided.replace('X', ""), "{case}");
                    assert_eq!(suggested_behind(doc), Vec::<String>::new(), "{case}");
                }
            }
        }
    }
}

#[test]
fn text_its_author_suggests_on_while_somebody_decides_stays_suggested() {
    for accept in [true, false] {
        for index in [1, 3, 7] {
            for third_hears_the_decision_first in [false, true] {
                let case = format!("accepted {accept}, typed at {index}");
                let clients = CLIENTS[usize::from(third_hears_the_decision_first)];
                let (docs, target) = suggested(Suggestion::Insertion, clients);
                let [cara, bob, other] = &docs;
                for (typed, letter) in (0u32..).zip(["X", "Y", "Z"]) {
                    let date = format!("2026-12-27T00:00:00.{}Z", 200 + typed);
                    let author = EditCtx::local("Cara", date).suggesting();
                    cara.insert_text(&author, at(index + typed), letter, FormatPolicy::Inherit)
                        .unwrap();
                }
                decide(bob, &target, accept);
                if third_hears_the_decision_first {
                    send(bob, other);
                    send(other, cara);
                }
                settle(&docs);
                for doc in &docs {
                    let segments = doc.story_segments("body").unwrap();
                    let stays: String = segments
                        .iter()
                        .filter(|segment| {
                            segment
                                .attributes
                                .get("ins")
                                .is_some_and(|ins| *ins != Any::Null)
                        })
                        .filter_map(|segment| match &segment.content {
                            SegmentContent::Text(text) => Some(text.as_str()),
                            _ => None,
                        })
                        .collect();
                    assert!(stays.starts_with("XYZ"), "{case}: {stays}");
                    assert_eq!(suggested_behind(doc), Vec::<String>::new(), "{case}");
                }
            }
        }
    }
}

#[test]
fn text_that_lands_further_behind_leaves_other_suggestions_alone() {
    let doc = EditingDoc::new(100);
    doc.create_story("body", "abcd", "Normal", "left").unwrap();
    doc.insert_text(&ctx("Cara").suggesting(), at(1), "N", FormatPolicy::Inherit)
        .unwrap();
    let block = |index, kind: &str, payload| RawOp::InsertEmbed {
        index,
        kind: kind.into(),
        payload,
        attrs: Default::default(),
    };
    let locked = vec![("lock".to_owned(), Any::from("sdtLocked"))];
    let blocks = vec![
        block(2, "blockSdt", locked),
        block(3, "columnBreak", Vec::new()),
    ];
    doc.apply_raw_ops("body", blocks, &ctx("Alice")).unwrap();
    doc.insert_embed(&ctx("Dora").suggesting(), at(4), "columnBreak", Vec::new())
        .unwrap();
    let authors = |doc: &EditingDoc| -> Vec<String> {
        let changes = doc.list_changes("body").unwrap();
        changes.into_iter().map(|change| change.author).collect()
    };
    assert_eq!(authors(&doc), ["Cara", "Dora"]);
    // The control stays, so the text goes behind both breaks.
    doc.replace_range(&ctx("Alice"), range(2, 3), "X").unwrap();
    assert_eq!(authors(&doc), ["Cara", "Dora"]);
}

#[test]
fn accepting_a_part_of_a_deletion_leaves_a_deletion_behind_it_alone() {
    for clients in CLIENTS {
        let (docs, _) = suggested(Suggestion::Deletion, clients);
        let [bob, _, dora] = &docs;
        let part = ChangeTarget::Range(range(1, 3));
        bob.accept_change(&ctx("Bob"), &part).unwrap();
        dora.delete_range(&ctx("Dora").suggesting(), range(7, 10))
            .unwrap();
        settle(&docs);
        for doc in &docs {
            assert_eq!(first_line(doc), format!("a[defg{BEHIND}]"), "{clients:?}");
            let segments = doc.story_segments("body").unwrap();
            let deletions: Vec<_> = segments
                .iter()
                .filter_map(
                    |segment| match (&segment.content, segment.attributes.get("del")) {
                        (SegmentContent::Text(text), Some(Any::Map(stamp))) => {
                            Some((text.as_str(), stamp["author"].to_string()))
                        }
                        _ => None,
                    },
                )
                .collect();
            let expected = [("defg", "Cara".to_owned()), (BEHIND, "Dora".to_owned())];
            assert_eq!(deletions, expected, "{clients:?}");
        }
    }
}
