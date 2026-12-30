use yrs::types::text::YChange;
use yrs::updates::decoder::Decode;
use yrs::updates::encoder::Encode;
use yrs::{Any, Out, ReadTxn, SharedRef, Text, Transact, Update};

use super::*;
use crate::page_references::Contents;
use crate::seed::fixture::Package;
use crate::{
    DocUndoManager, FormatPolicy, KIND_KEY, Position, SegmentContent, StoryRange, UndoCaptureMode,
};

mod reads;
mod turns;

const BODY: &str = "body";

/// The contents lines of `body` without their links, with simple fields if `simple`, and with the
/// first one in the paragraph in which the contents begin if `joined`.
fn unlinked(body: &str, simple: bool, joined: bool) -> String {
    let [begin, separate, end] = ["begin", "separate", "end"]
        .map(|kind| format!(r#"<w:r><w:fldChar w:fldCharType="{kind}"/></w:r>"#));
    let mut body = body.replace("</w:hyperlink>", "");
    for i in 0..3 {
        body = body.replace(&format!(r#"<w:hyperlink w:anchor="Entry{i}">"#), "");
        if simple {
            let code = format!(" PAGEREF Entry{i} \\h ");
            body = body.replace(
                &format!(
                    r#"{begin}<w:r><w:instrText xml:space="preserve">{code}</w:instrText></w:r>{separate}"#
                ),
                &format!(r#"<w:fldSimple w:instr="{code}">"#),
            );
        }
    }
    if simple {
        body = body.replace(&format!("</w:t></w:r>{end}"), "</w:t></w:r></w:fldSimple>");
    }
    if joined {
        body = body.replacen("</w:p><w:p>", "", 1);
    }
    body
}

/// One contents line per value, each showing the page of the heading with its index.
fn contents(values: &[&str], headings: usize) -> String {
    let begin = r#"<w:r><w:fldChar w:fldCharType="begin"/></w:r>"#;
    let separate = r#"<w:r><w:fldChar w:fldCharType="separate"/></w:r>"#;
    let end = r#"<w:r><w:fldChar w:fldCharType="end"/></w:r>"#;
    let bold = "<w:rPr><w:b/></w:rPr>";
    let mut body = format!(
        r#"<w:p>{begin}<w:r><w:instrText xml:space="preserve"> TOC </w:instrText></w:r>{separate}</w:p>"#
    );
    for (i, value) in values.iter().enumerate() {
        body.push_str(&format!(
            r#"<w:p><w:hyperlink w:anchor="Entry{i}"><w:r>{bold}<w:t>Intro</w:t></w:r><w:r><w:tab/></w:r>{begin}<w:r><w:instrText xml:space="preserve"> PAGEREF Entry{i} \h </w:instrText></w:r>{separate}<w:r>{bold}<w:t>{value}</w:t></w:r>{end}</w:hyperlink></w:p>"#
        ));
    }
    body.push_str(&format!("<w:p>{end}</w:p>"));
    for i in 0..headings {
        let name = i % values.len();
        body.push_str(&format!(
            r#"<w:p><w:bookmarkStart w:id="{i}" w:name="Entry{name}"/><w:r><w:t>T</w:t></w:r><w:bookmarkEnd w:id="{i}"/></w:p>"#
        ));
    }
    body
}

fn linked(values: &[&str]) -> Vec<u8> {
    Package::new(&contents(values, values.len())).bytes()
}

fn seed(bytes: &[u8]) -> EditingDoc {
    let doc = EditingDoc::new(100);
    crate::seed_from_docx(&doc, bytes).unwrap();
    doc
}

struct Peer {
    doc: EditingDoc,
    undo: DocUndoManager,
}

impl Peer {
    fn new(id: u64, state: &[u8], source: &EditingDoc) -> Self {
        let doc = EditingDoc::build(id, true);
        doc.load_state_v1(state).unwrap();
        doc.retain_source(crate::identity::SourcePackage::Ready(
            source.source_index().unwrap(),
        ));
        *doc.metadata.lock().unwrap() = source.source_metadata();
        let mut undo = doc.undo_manager();
        undo.set_capture_mode(UndoCaptureMode::Manual);
        Self { doc, undo }
    }

    fn of(id: u64, source: &EditingDoc) -> Self {
        Self::new(id, &source.encode_state_as_update_v1(), source)
    }

    fn read(&self, other: &Self) {
        self.doc.apply_update_v1(&other.state()).unwrap();
    }

    fn state(&self) -> Vec<u8> {
        self.doc.encode_state_as_update_v1()
    }
}

/// Every page reference and the text it shows.
fn fields(doc: &EditingDoc) -> Vec<(Hook<MapRef>, String)> {
    let txn = doc.doc.transact();
    let story = crate::story_ref(&txn, BODY).unwrap();
    let mut fields = Vec::new();
    for diff in story.diff(&txn, YChange::identity) {
        if let Out::YMap(map) = diff.insert
            && crate::map_string(&map, &txn, "fieldType").as_deref() == Some("PAGEREF")
        {
            let shown = crate::map_string(&map, &txn, "displayText").unwrap();
            fields.push((map.hook(), shown));
        }
    }
    fields
}

fn shown(doc: &EditingDoc) -> Vec<String> {
    fields(doc).into_iter().map(|(_, shown)| shown).collect()
}

fn write(doc: &EditingDoc, values: &[&str]) -> usize {
    let changes: Vec<_> = fields(doc)
        .into_iter()
        .zip(values)
        .map(|((field, _), value)| (field, value.to_string()))
        .collect();
    doc.write_page_numbers(&changes)
}

/// An update in which every heading is on the page `value`.
fn refresh(doc: &EditingDoc, value: &str) -> usize {
    let mut contents = Contents::new(&doc.source_index().unwrap());
    contents.sync(doc, 1);
    let changes = contents
        .references(doc)
        .unwrap()
        .settle(&doc.number_copy().unwrap(), |_, labels| {
            Some(vec![value.to_owned(); labels.len()])
        })
        .unwrap();
    doc.write_page_numbers(&changes)
}

fn type_at(doc: &EditingDoc, at: u32, value: &str) {
    doc.insert_text(
        &EditCtx::local("", ""),
        Position::new(BODY, at),
        value,
        FormatPolicy::Inherit,
    )
    .unwrap();
}

fn line_start(doc: &EditingDoc, line: usize) -> u32 {
    let txn = doc.doc.transact();
    let story = crate::story_ref(&txn, BODY).unwrap();
    crate::op::para_bounds(&story, &txn)[line].start
}

fn exchange(peers: &[Peer], order: &[usize]) {
    let snapshots: Vec<_> = peers.iter().map(Peer::state).collect();
    for &source in order {
        for (i, peer) in peers.iter().enumerate() {
            if source != i {
                peer.doc.apply_update_v1(&snapshots[source]).unwrap();
            }
        }
    }
}

fn settle(peers: &[Peer]) {
    let updates = peers
        .iter()
        .map(|peer| Update::decode_v1(&peer.state()).unwrap());
    let merged = Update::merge_updates(updates).encode_v1();
    for peer in peers {
        peer.doc.apply_update_v1(&merged).unwrap();
    }
    for peer in &peers[1..] {
        assert_eq!(peer.state(), peers[0].state());
        assert_eq!(shown(&peer.doc), shown(&peers[0].doc));
    }
}

const TWO: [[usize; 2]; 2] = [[0, 1], [1, 0]];

#[test]
fn a_linked_number_is_one_unit_with_the_marks_of_its_text() {
    let doc = seed(&linked(&["12"]));
    let segments = doc.story_segments(BODY).unwrap();
    let number = segments
        .iter()
        .position(|segment| {
            matches!(&segment.content, SegmentContent::OtherEmbed { payload, .. }
                if payload.contains_key(LINK_RUNS))
        })
        .unwrap();
    let SegmentContent::OtherEmbed { kind, payload } = &segments[number].content else {
        unreachable!()
    };
    assert_eq!(kind, "field");
    assert_eq!(payload["displayText"], Any::from("12"));
    let attributes = &segments[number].attributes;
    assert!(attributes.contains_key("bold") && attributes.contains_key("hyperlink"));
    assert_eq!(
        attributes["hyperlink"],
        segments[number - 1].attributes["hyperlink"]
    );
}

#[test]
fn an_update_is_an_undo_step_of_its_own() {
    for mode in [UndoCaptureMode::Auto, UndoCaptureMode::Manual] {
        let source = seed(&linked(&["3"]));
        let mut peer = Peer::of(101, &source);
        peer.undo.set_capture_mode(mode);
        let title = |doc: &EditingDoc| doc.paragraphs(BODY).unwrap()[1].text.clone();
        let line = line_start(&peer.doc, 1);
        type_at(&peer.doc, line, "a");
        assert_eq!(refresh(&peer.doc, "12"), 1);
        assert_eq!(refresh(&peer.doc, "12"), 0);
        type_at(&peer.doc, line, "b");
        assert_eq!(peer.undo.undo_depth(), 3);
        for (start, number) in [("aI", "12"), ("aI", "3"), ("I", "3")] {
            assert!(peer.undo.undo());
            assert!(title(&peer.doc).starts_with(start));
            assert_eq!(shown(&peer.doc), [number]);
        }
        for number in ["3", "12", "12"] {
            assert!(peer.undo.redo());
            assert_eq!(shown(&peer.doc), [number]);
        }
    }
}

#[test]
fn undo_gives_back_the_original_bytes() {
    let bytes = linked(&["3", "x", "iv"]);
    let doc = seed(&bytes);
    let before = doc.story_segments(BODY).unwrap();
    let mut undo = doc.undo_manager();
    assert_eq!(refresh(&doc, "12"), 3);
    assert!(undo.undo());
    assert_eq!(doc.story_segments(BODY).unwrap(), before);
    assert_eq!(doc.save_docx().unwrap().bytes, bytes);
}

#[test]
fn a_save_plan_keeps_the_segments_of_changed_paragraphs_only() {
    let doc = seed(&linked(&["8", "9"]));
    type_at(&doc, line_start(&doc, 1), "x");
    assert_eq!(doc.segments_kept_by_a_save_plan(), (0, false, 1));
    assert_eq!(write(&doc, &["8", "7"]), 1);
    assert_eq!(doc.segments_kept_by_a_save_plan(), (1, false, 2));
}

#[test]
fn concurrent_updates_keep_one_number_and_save_as_patches() {
    let source = seed(&linked(&["9"; 3]));
    let segments = |doc: &EditingDoc| {
        let segments = doc.story_segments(BODY).unwrap().into_iter();
        segments
            .map(|segment| segment.attributes)
            .collect::<Vec<_>>()
    };
    let original = segments(&source);
    for ids in [[101, 102], [102, 101]] {
        for (undo, order) in TWO.iter().enumerate() {
            let mut group = ids.map(|id| Peer::of(id, &source));
            for (peer, value) in group.iter().zip(["12", "34"]) {
                assert_eq!(refresh(&peer.doc, value), 3);
            }
            exchange(&group, order);
            settle(&group);
            let winner = if ids[0] > ids[1] { "12" } else { "34" };
            let won = usize::from(winner == "34");
            assert_eq!(shown(&group[0].doc), [winner; 3]);
            assert_eq!(group[undo].undo.undo(), undo == won);
            settle(&group);
            let value = if undo == won { "9" } else { winner };
            assert_eq!(shown(&group[0].doc), [value; 3]);
            assert_eq!(refresh(&group[1 - undo].doc, "56"), 3);
            settle(&group);
            for peer in &group {
                assert_eq!(shown(&peer.doc), ["56"; 3]);
                assert_eq!(segments(&peer.doc), original);
                let plan = peer.doc.paragraph_save_plan();
                let part = &plan.spliced_parts[0];
                assert!(part.legacy_paragraphs.is_empty(), "{part:?}");
                assert_eq!(part.paragraph_patches.len(), 3, "{part:?}");
            }
        }
    }
}

#[test]
fn an_undone_update_restores_the_field_over_a_concurrent_one() {
    let source = seed(&linked(&["99"]));
    let mut group = [102, 101].map(|id| Peer::of(id, &source));
    write(&group[0].doc, &["12"]);
    write(&group[1].doc, &["34"]);
    exchange(&group, &[0, 1]);
    assert_eq!(shown(&group[0].doc), ["12"]);
    assert!(group[0].undo.undo());
    settle(&group);
    assert_eq!(shown(&group[1].doc), ["99"]);
}

#[derive(Clone, Copy, Debug)]
enum Action {
    X,
    Y,
    Undo,
    Redo,
}

/// The one page reference, whose payload agrees with the text it shows.
fn only_number(doc: &EditingDoc) -> String {
    let segments = doc.story_segments(BODY).unwrap();
    let payload = segments
        .iter()
        .find_map(|segment| match &segment.content {
            SegmentContent::OtherEmbed { payload, .. }
                if payload.get("fieldType") == Some(&Any::from("PAGEREF")) =>
            {
                Some(payload)
            }
            _ => None,
        })
        .unwrap();
    let (Any::String(display), Any::String(data)) =
        (&payload["displayText"], &payload["fieldData"])
    else {
        panic!("missing text");
    };
    let data: serde_json::Value = serde_json::from_str(data).unwrap();
    for key in ["content", "fieldResult"] {
        if let Some(runs) = data.get(key) {
            assert_eq!(runs[0]["content"][0]["text"], display.as_ref());
        }
    }
    display.to_string()
}

#[test]
fn two_people_update_undo_and_redo_in_any_order() {
    use Action::{Redo, Undo, X, Y};
    let simple = r#"<w:p><w:fldSimple w:instr="PAGEREF Silver"><w:r><w:t>99</w:t></w:r></w:fldSimple></w:p>"#;
    let act = |peer: &mut Peer, path: &[Action]| {
        for action in path {
            match action {
                X => _ = write(&peer.doc, &["12"]),
                Y => _ = write(&peer.doc, &["34"]),
                Undo => _ = peer.undo.undo(),
                Redo => _ = peer.undo.redo(),
            }
        }
    };
    let mut paths = vec![vec![]];
    for first in [X, Y, Undo, Redo] {
        paths.push(vec![first]);
        paths.extend([X, Y, Undo, Redo].map(|second| vec![first, second]));
    }
    for bytes in [linked(&["99"]), Package::new(simple).bytes()] {
        let source = seed(&bytes);
        for ids in [[101, 102], [102, 101]] {
            for (left, right) in paths.iter().flat_map(|l| paths.iter().map(move |r| (l, r))) {
                for (order, concurrent) in TWO.iter().flat_map(|o| [(o, false), (o, true)]) {
                    let mut group = ids.map(|id| Peer::of(id, &source));
                    if concurrent {
                        write(&group[0].doc, &["12"]);
                        write(&group[1].doc, &["34"]);
                        exchange(&group, order);
                    }
                    act(&mut group[0], left);
                    act(&mut group[1], right);
                    exchange(&group, order);
                    settle(&group);
                    let value = only_number(&group[0].doc);
                    assert!(matches!(value.as_str(), "99" | "12" | "34"));
                    assert_eq!(write(&group[0].doc, &["56"]), 1);
                    settle(&group);
                    for peer in &group {
                        assert_eq!(only_number(&peer.doc), "56");
                    }
                }
            }
        }
    }
}

#[test]
fn deleting_the_last_bookmark_reveals_the_previous_target() {
    let doc = seed(&Package::new(&contents(&["9"], 2)).bytes());
    let end = doc.story_len(BODY).unwrap();
    doc.remove_paragraph_records(BODY, end - 2, end).unwrap();
    assert_eq!(refresh(&doc, "12"), 1);
    assert_eq!(shown(&doc), ["12"]);
}

#[test]
fn a_line_deleted_by_one_person_takes_the_number_another_updates_with_it() {
    for ids in [[101, 102], [102, 101]] {
        for order in &TWO {
            let source = seed(&linked(&["8", "9"]));
            let mut group = ids.map(|id| Peer::of(id, &source));
            let (start, end) = (line_start(&source, 1), line_start(&source, 2));
            group[0]
                .doc
                .delete_range(&EditCtx::local("", ""), StoryRange::new(BODY, start, end))
                .unwrap();
            assert_eq!(refresh(&group[1].doc, "12"), 2);
            exchange(&group, order);
            settle(&group);
            assert_eq!(shown(&group[0].doc), ["12"]);
            assert!(group[0].undo.undo());
            settle(&group);
            let restored = shown(&group[0].doc);
            assert!(restored.len() == 2 && restored[1] == "12", "{restored:?}");
            refresh(&group[1].doc, "56");
            settle(&group);
            assert_eq!(shown(&group[0].doc), ["56"; 2]);
        }
    }
}

/// The text of every field that shows a number, in a link or not.
fn numbers(doc: &EditingDoc) -> Vec<String> {
    let segments = doc.story_segments(BODY).unwrap().into_iter();
    let fields = segments.filter_map(|segment| match segment.content {
        SegmentContent::OtherEmbed { payload, .. } => Some(payload),
        _ => None,
    });
    let mut numbers = Vec::new();
    for payload in fields {
        let kind = payload.get("fieldType");
        if ![Some(&Any::from("PAGEREF")), Some(&Any::from("TOC"))].contains(&kind) {
            continue;
        }
        let (Some(Any::String(text)), Some(Any::String(_))) =
            (payload.get("displayText"), payload.get("fieldData"))
        else {
            panic!("a field came back empty: {payload:?}");
        };
        if text.parse::<u32>().is_ok() {
            numbers.push(text.to_string());
        }
    }
    numbers
}

/// All read each other until nothing is left to repair, and then hold the same story.
fn share(peers: &[Peer]) {
    for _ in 0..3 {
        exchange(peers, &(0..peers.len()).collect::<Vec<_>>());
    }
    let first = peers[0].doc.story_segments(BODY).unwrap();
    for peer in &peers[1..] {
        assert_eq!(peer.doc.story_segments(BODY).unwrap(), first);
    }
}

/// The document saved and opened again, unless only the browser's save writes its lines.
fn reopened(doc: &EditingDoc) -> Option<EditingDoc> {
    Some(seed(&doc.save_docx().ok()?.bytes))
}

/// What another person does with a line that somebody deleted and then brings back.
#[derive(Clone, Copy, Debug, PartialEq)]
enum Other {
    Updates,
    UpdatesTwice,
    SavesAndReopens,
    IsTwoPeople,
}

#[test]
fn undo_and_redo_survive_updates_that_arrive_out_of_order() {
    let body = unlinked(&contents(&["8", "9"], 2), false, false);
    let source = seed(&Package::new(&body).bytes());
    let orders = [[101, 102, 103], [103, 102, 101], [102, 103, 101]];
    for (earlier, ids) in [false, true]
        .into_iter()
        .flat_map(|earlier| orders.map(|ids| (earlier, ids)))
    {
        for writers in [vec![1], vec![1, 2], vec![2, 1]] {
            let what = format!("earlier {earlier} {ids:?} {writers:?}");
            let mut group = ids.map(|id| Peer::of(id, &source));
            if earlier {
                for writer in [1, 2] {
                    type_at(&group[writer].doc, 0, "x");
                }
                share(&group);
            }
            let line = |doc| StoryRange::new(BODY, line_start(doc, 1), line_start(doc, 2));
            let range = line(&group[0].doc);
            let ctx = EditCtx::local("", "");
            group[0].doc.delete_range(&ctx, range).unwrap();
            for (&writer, number) in writers.iter().zip(["12", "34"]) {
                let doc = &group[writer].doc;
                type_at(doc, 0, "y");
                let seen = doc.doc.transact().state_vector();
                assert_eq!(refresh(doc, number), 2, "{what}");
                let late = doc.doc.transact().encode_state_as_update_v1(&seen);
                group[0].doc.apply_update_v1(&late).unwrap();
            }
            for _ in 0..2 {
                assert!(group[0].undo.undo(), "{what}");
                let back = numbers(&group[0].doc);
                assert_eq!(back.len(), 2, "{what}: {back:?}");
                assert!(
                    ["8", "12", "34"].contains(&back[0].as_str()),
                    "{what}: {back:?}"
                );
                assert!(group[0].undo.redo(), "{what}");
                assert_eq!(numbers(&group[0].doc).len(), 1, "{what}");
            }
            assert!(group[0].undo.undo(), "{what}");
            share(&group);
            let back = numbers(&group[0].doc);
            assert_eq!(back.len(), 2, "{what}: {back:?}");
            assert_eq!(refresh(&group[2].doc, "78"), 2, "{what}");
            share(&group);
            let saved = reopened(&group[0].doc).map(|doc| numbers(&doc));
            assert!(saved.is_none_or(|saved| saved == ["78", "78"]), "{what}");
        }
    }
}

#[test]
fn undo_brings_back_a_line_with_the_last_number_others_gave_it() {
    let source = contents(&["8", "9"], 2);
    let forms = [
        source.clone(),
        source.replacen("</w:p><w:p>", "", 1),
        unlinked(&source, false, false),
        unlinked(&source, false, true),
        unlinked(&source, true, false),
        unlinked(&source, true, true),
    ];
    let others = [
        Other::Updates,
        Other::UpdatesTwice,
        Other::SavesAndReopens,
        Other::IsTwoPeople,
    ];
    for (form, body) in forms.iter().enumerate() {
        let linked = form < 2;
        let source = seed(&Package::new(body).bytes());
        assert_eq!(numbers(&source), ["8", "9"], "{form}");
        // The first line, the second one, and both.
        let first = usize::from(![1, 3, 5].contains(&form));
        for (from, to) in [
            (first, first + 1),
            (first + 1, first + 2),
            (first, first + 2),
        ] {
            for other in others {
                for ids in [[101, 102, 103], [103, 102, 101]] {
                    let what = format!("form {form} lines {from}..{to} {other:?} {ids:?}");
                    let mut group = ids.map(|id| Peer::of(id, &source));
                    let range =
                        StoryRange::new(BODY, line_start(&source, from), line_start(&source, to));
                    let ctx = EditCtx::local("", "");
                    group[0].doc.delete_range(&ctx, range).unwrap();
                    assert_eq!(refresh(&group[1].doc, "12"), 2, "{what}");
                    let mut last = vec!["12"];
                    match other {
                        Other::Updates => {}
                        Other::UpdatesTwice => {
                            assert_eq!(refresh(&group[1].doc, "34"), 2, "{what}");
                            last = vec!["34"];
                        }
                        Other::SavesAndReopens => {
                            group[1].read(&group[0]);
                            group[1] = Peer::new(104, &group[1].state(), &source);
                        }
                        Other::IsTwoPeople => {
                            assert_eq!(refresh(&group[2].doc, "56"), 2, "{what}");
                            last.push("56");
                        }
                    }
                    let [deleter, writer, third] = &group;
                    deleter.read(writer);
                    deleter.read(third);
                    assert!(group[0].undo.undo(), "{what}");
                    share(&group);
                    for peer in &group {
                        let back = numbers(&peer.doc);
                        assert_eq!(back.len(), 2, "{what}: {back:?}");
                        for (line, number) in back.iter().enumerate() {
                            let deleted = (from - first..to - first).contains(&line);
                            // A link keeps the number of the file for such an undo.
                            let right = if linked && deleted {
                                *number == ["8", "9"][line]
                            } else {
                                last.contains(&number.as_str())
                            };
                            assert!(right, "{what}: {back:?}");
                        }
                        if let Some(saved) = reopened(&peer.doc) {
                            assert_eq!(numbers(&saved), back, "{what}");
                        }
                    }
                    assert_eq!(refresh(&group[2].doc, "78"), 2, "{what}");
                    share(&group);
                    if let Some(saved) = reopened(&group[0].doc) {
                        assert_eq!(numbers(&saved), ["78", "78"], "{what}");
                    }
                }
            }
        }
    }
}

#[test]
fn no_kind_of_field_but_a_page_reference_becomes_a_unit_in_a_link() {
    for code in ["PAGE", "REF Entry0", "PAGEREFS Entry0"] {
        let body = contents(&["9"], 1).replace("PAGEREF Entry0", code);
        let doc = seed(&Package::new(&body).bytes());
        let segments = doc.story_segments(BODY).unwrap();
        assert!(segments.iter().all(|segment| match &segment.content {
            SegmentContent::OtherEmbed { payload, .. } => !payload.contains_key(LINK_RUNS),
            _ => true,
        }));
    }
}
