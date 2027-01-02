//! Cara's suggestion, something right behind it, somebody who writes in or beside it, and Bob who
//! may decide it at the same moment, in every combination and in both client orders. The right
//! result is not written down: everybody changes a replica of their own, and what each of them
//! changed, unit by unit, put together, is what all replicas must hold in the end.

use std::collections::{BTreeMap, BTreeSet};

use docx_edit::*;
use yrs::Any;

const STAMPS: [&str; 2] = ["ins", "del"];
/// The suggestion covers `1..END` of the first paragraph.
const END: u32 = 5;

/// Every unit of the story with the ids of its suggestions.
type Units = BTreeMap<String, [Option<String>; 2]>;
type Edit = fn(&EditingDoc, &mut Clock);
type Named = (&'static str, Edit);

/// Gives every keystroke a time of its own, as the editors do.
struct Clock(u32);

impl Clock {
    fn plain(&mut self, author: &str) -> EditCtx {
        self.0 += 1;
        EditCtx::local(author, format!("2026-12-27T00:00:00.{:03}Z", self.0))
    }

    fn suggesting(&mut self, author: &str) -> EditCtx {
        self.plain(author).suggesting()
    }
}

fn at(index: u32) -> Position {
    Position::new("body", index)
}

fn range(start: u32, end: u32) -> StoryRange {
    StoryRange::new("body", start, end)
}

fn put(doc: &EditingDoc, ctx: &EditCtx, index: u32, text: &str) {
    doc.insert_text(ctx, at(index), text, FormatPolicy::Inherit)
        .unwrap();
}

fn unit_behind(doc: &EditingDoc, ctx: &EditCtx, kind: &str) {
    doc.insert_embed(ctx, at(END), kind, Vec::new()).unwrap();
}

fn bold() -> InlineFormatDelta {
    InlineFormatDelta {
        bold: Patch::Set(true),
        ..InlineFormatDelta::default()
    }
}

const KINDS: [Named; 2] = [
    ("a deletion", |doc, clock| {
        doc.delete_range(&clock.suggesting("Cara"), range(1, END))
            .unwrap();
    }),
    ("new text", |doc, clock| {
        put(doc, &clock.suggesting("Cara"), 1, "NEWS");
    }),
];

const BEHIND: [Named; 13] = [
    ("plain text", |doc, clock| {
        put(doc, &clock.plain("Dora"), END, "Y");
    }),
    ("suggested text", |doc, clock| {
        put(doc, &clock.suggesting("Dora"), END, "Y");
    }),
    ("a suggested deletion", |doc, clock| {
        doc.delete_range(&clock.suggesting("Dora"), range(END, END + 3))
            .unwrap();
    }),
    ("bold text", |doc, clock| {
        doc.format_range(&clock.plain("Dora"), range(END, END + 3), &bold())
            .unwrap();
    }),
    ("a deletion over the edge", |doc, clock| {
        doc.delete_range(&clock.plain("Dora"), range(END - 1, END + 2))
            .unwrap();
    }),
    ("a paragraph mark", |doc, clock| {
        doc.split_paragraph(&clock.plain("Dora"), at(END), None)
            .unwrap();
    }),
    ("a line break", |doc, clock| {
        doc.insert_hard_break(&clock.plain("Dora"), at(END))
            .unwrap();
    }),
    ("a suggested column break", |doc, clock| {
        unit_behind(doc, &clock.suggesting("Dora"), "columnBreak");
    }),
    ("a column break", |doc, clock| {
        unit_behind(doc, &clock.plain("Dora"), "columnBreak");
    }),
    ("a page break", |doc, clock| {
        unit_behind(doc, &clock.plain("Dora"), "pageBreak");
    }),
    ("a suggested page break", |doc, clock| {
        unit_behind(doc, &clock.suggesting("Dora"), "pageBreak");
    }),
    ("a suggested picture", |doc, clock| {
        unit_behind(doc, &clock.suggesting("Dora"), "image");
    }),
    ("a suggested field", |doc, clock| {
        unit_behind(doc, &clock.suggesting("Dora"), "field");
    }),
];

const EDITS: [Named; 8] = [
    ("Alice types inside", |doc, clock| {
        put(doc, &clock.plain("Alice"), 3, "X");
    }),
    ("Alice suggests inside", |doc, clock| {
        put(doc, &clock.suggesting("Alice"), 3, "X");
    }),
    ("Alice replaces a letter inside", |doc, clock| {
        doc.replace_range(&clock.plain("Alice"), range(3, 4), "X")
            .unwrap();
    }),
    ("Alice inserts a page break inside", |doc, clock| {
        doc.insert_embed(&clock.plain("Alice"), at(3), "pageBreak", Vec::new())
            .unwrap();
    }),
    ("Alice types at the end", |doc, clock| {
        put(doc, &clock.plain("Alice"), END, "X");
    }),
    ("Cara goes on at the end", |doc, clock| {
        put(doc, &clock.suggesting("Cara"), END, "O");
        put(doc, &clock.suggesting("Cara"), END + 1, "P");
    }),
    ("Cara goes on inside", |doc, clock| {
        put(doc, &clock.suggesting("Cara"), 3, "O");
    }),
    ("Cara deletes on in front", |doc, clock| {
        doc.delete_range(&clock.suggesting("Cara"), range(0, 1))
            .unwrap();
    }),
];

/// The units of the story in their order.
fn ordered(doc: &EditingDoc) -> Vec<(String, [Option<String>; 2])> {
    let mut units = Vec::new();
    let mut seen = BTreeMap::<String, u32>::new();
    for segment in doc.story_segments("body").unwrap() {
        let stamps = STAMPS.map(|key| match segment.attributes.get(key) {
            Some(Any::Map(stamp)) => Some(stamp["id"].to_string()),
            _ => None,
        });
        let names: Vec<String> = match segment.content {
            SegmentContent::Text(text) => text.chars().map(String::from).collect(),
            SegmentContent::Pilcrow(_) => vec!["mark".to_owned()],
            SegmentContent::OtherEmbed { kind, .. } => vec![kind],
        };
        for name in names {
            let count = seen.entry(name.clone()).or_default();
            *count += 1;
            units.push((format!("{name}{count}"), stamps.clone()));
        }
    }
    units
}

fn units(doc: &EditingDoc) -> Units {
    ordered(doc).into_iter().collect()
}

fn settle(docs: &[EditingDoc]) {
    for _ in 0..2 {
        for from in docs {
            for to in docs {
                to.apply_update_v1(&from.encode_state_as_update_v1())
                    .unwrap();
            }
        }
    }
}

struct Case<'a> {
    kind: &'a Named,
    behind: Option<&'a Named>,
    at_once: bool,
    edit: &'a Named,
    decision: Option<bool>,
    clients: [u64; 4],
}

/// What is wrong in the end, if anything.
fn run(state: &[u8], case: &Case) -> Option<String> {
    let mut clock = Clock(100);
    let docs = case.clients.map(EditingDoc::new);
    for doc in &docs {
        doc.apply_update_v1(state).unwrap();
    }
    let [alice, bob, cara, dora] = &docs;
    (case.kind.1)(cara, &mut clock);
    settle(&docs);
    let id = bob.list_changes("body").unwrap()[0].revision_id.clone();
    if let Some(behind) = case.behind.filter(|_| !case.at_once) {
        (behind.1)(dora, &mut clock);
        settle(&docs);
    }

    let mut expected = units(alice);
    let mut gone = BTreeSet::new();
    let mut decided = BTreeMap::new();
    let mut change = |doc: &EditingDoc, deciding: bool, act: &mut dyn FnMut(&EditingDoc)| {
        let before = units(doc);
        act(doc);
        let after = units(doc);
        gone.extend(
            before
                .keys()
                .filter(|name| !after.contains_key(*name))
                .cloned(),
        );
        for (name, stamps) in after {
            let Some(old) = before.get(&name) else {
                expected.insert(name, stamps);
                continue;
            };
            for (slot, (new, old)) in stamps.iter().zip(old).enumerate() {
                if new != old {
                    expected.get_mut(&name).unwrap()[slot] = new.clone();
                    if deciding {
                        decided.insert((name.clone(), slot), old.clone());
                    }
                }
            }
        }
    };
    let writer = if case.edit.0.starts_with("Cara") {
        cara
    } else {
        alice
    };
    let before = units(writer);
    change(writer, false, &mut |doc| (case.edit.1)(doc, &mut clock));
    let behind_edit: BTreeSet<String> = ordered(writer)
        .into_iter()
        .skip_while(|(name, stamps)| before.get(name) == Some(stamps))
        .skip(1)
        .map(|(name, _)| name)
        .collect();
    // The suggestion of somebody else who deletes the text right behind at the same moment.
    let mut second = None;
    if let Some(behind) = case.behind.filter(|_| case.at_once) {
        change(dora, false, &mut |doc| (behind.1)(doc, &mut clock));
        if behind.0 == "a suggested deletion" {
            second = ordered(dora)[END as usize].1[1].clone();
        }
    }
    if let Some(accept) = case.decision {
        let target = ChangeTarget::Revision(id);
        change(bob, true, &mut |doc| {
            let ctx = EditCtx::local("Bob", "");
            if accept {
                doc.accept_change(&ctx, &target).unwrap();
            } else {
                doc.reject_change(&ctx, &target).unwrap();
            }
        });
    }
    settle(&docs);

    let found = units(alice);
    if docs.iter().any(|doc| units(doc) != found) {
        return Some("the replicas differ".to_owned());
    }
    expected.retain(|name, _| !gone.contains(name));
    if !expected.keys().eq(found.keys()) {
        return Some(format!(
            "{:?} instead of {:?}",
            found.keys(),
            expected.keys()
        ));
    }
    // That suggestion may be lost or go over to the new text: the marks tell neither from the old
    // suggestion.
    let mut tied = Vec::new();
    if case.kind.0 == "a deletion" {
        tied.extend(["f1", "g1", "h1"]);
    }
    if case.edit.0.ends_with("at the end") {
        tied.extend(["X1", "O1", "P1"]);
    }
    for (name, stamps) in &expected {
        for (slot, key) in STAMPS.into_iter().enumerate() {
            // The part of the decided suggestion behind the edit waits for a decision of its own.
            let waits = behind_edit.contains(name)
                && found[name][slot].is_some()
                && decided.get(&(name.clone(), slot)) == Some(&found[name][slot]);
            let tie = second.is_some()
                && key == "del"
                && tied.contains(&name.as_str())
                && (found[name][slot].is_none() || found[name][slot] == second);
            let known = waits || tie;
            if found[name][slot] != stamps[slot] && !known {
                return Some(format!("{name}: {:?} instead of {stamps:?}", found[name]));
            }
        }
    }
    None
}

#[test]
fn concurrent_edits_around_a_suggestion_add_up() {
    let origin = EditingDoc::new(100);
    origin
        .create_story("body", "abcdefghijkl", "Normal", "left")
        .unwrap();
    let state = origin.encode_state_as_update_v1();
    let behind: Vec<_> = [(None, false)]
        .into_iter()
        .chain(
            BEHIND
                .iter()
                .flat_map(|third| [(Some(third), false), (Some(third), true)]),
        )
        .collect();
    let mut wrong = Vec::new();
    let mut cases = 0;
    for kind in &KINDS {
        for &(behind, at_once) in &behind {
            for edit in &EDITS {
                // Two page breaks of one moment would have one name here.
                if at_once
                    && edit.0.contains("page break")
                    && behind.is_some_and(|third| third.0.contains("page break"))
                {
                    continue;
                }
                for decision in [None, Some(true), Some(false)] {
                    for clients in [[201, 202, 203, 204], [204, 203, 202, 201]] {
                        let case = Case {
                            kind,
                            behind,
                            at_once,
                            edit,
                            decision,
                            clients,
                        };
                        cases += 1;
                        if let Some(why) = run(&state, &case) {
                            let third = behind.map_or("nothing", |third| third.0);
                            wrong.push(format!(
                                "{}, {third} behind it (at once {at_once}), {}, accepted {decision:?}, {clients:?}: {why}",
                                kind.0, edit.0
                            ));
                        }
                    }
                }
            }
        }
    }
    assert!(
        wrong.is_empty(),
        "{} of {cases}:\n{}",
        wrong.len(),
        wrong.join("\n")
    );
}
