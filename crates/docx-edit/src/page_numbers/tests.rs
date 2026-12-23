use yrs::Update;
use yrs::updates::decoder::Decode;
use yrs::updates::encoder::Encode;

use super::*;
use crate::seed::fixture::{Package, para};
use crate::{DocUndoManager, FormatPolicy, Position, SegmentContent, UndoCaptureMode};

mod turns;

const BODY: &str = "body";

fn package(values: &[&str]) -> Vec<u8> {
    let mut body = String::new();
    for (i, value) in values.iter().enumerate() {
        body.push_str(&para(
            &format!("{:08X}", i + 1),
            &format!("<w:r><w:t>Intro</w:t><w:tab/><w:t>{value}</w:t></w:r>"),
        ));
    }
    Package::new(&body).bytes()
}

fn linked(values: &[&str], suffix: &str, targets: usize) -> Vec<u8> {
    Package::new(&contents(values, suffix, targets)).bytes()
}

fn contents(values: &[&str], suffix: &str, targets: usize) -> String {
    let begin = r#"<w:r><w:fldChar w:fldCharType="begin"/></w:r>"#;
    let separate = r#"<w:r><w:fldChar w:fldCharType="separate"/></w:r>"#;
    let end = r#"<w:r><w:fldChar w:fldCharType="end"/></w:r>"#;
    let bold = "<w:rPr><w:b/></w:rPr>";
    let mut body = String::new();
    if targets > 0 {
        body.push_str(&format!(
            r#"<w:p>{begin}<w:r><w:instrText xml:space="preserve"> TOC </w:instrText></w:r>{separate}</w:p>"#
        ));
    }
    for (i, value) in values.iter().enumerate() {
        body.push_str(&format!(
            r#"<w:p><w:hyperlink w:anchor="Entry{i}"><w:r>{bold}<w:t>Intro</w:t></w:r>
            <w:r><w:tab/></w:r>{begin}<w:r><w:instrText xml:space="preserve"> PAGEREF Entry{i} \h </w:instrText></w:r>
            {separate}<w:r>{bold}<w:t>{value}</w:t></w:r>{end}</w:hyperlink>"#
        ));
        if i == 0 && !suffix.is_empty() {
            body.push_str(&format!(
                r#"<w:r><w:t xml:space="preserve">{suffix}</w:t></w:r>"#
            ));
        }
        body.push_str("</w:p>");
    }
    if targets > 0 {
        body.push_str(&format!("<w:p>{end}</w:p>"));
    }
    for i in 0..targets {
        let name = i % values.len();
        body.push_str(&format!(
            r#"<w:p><w:bookmarkStart w:id="{i}" w:name="Entry{name}"/>
            <w:r><w:t>T</w:t></w:r><w:bookmarkEnd w:id="{i}"/></w:p>"#
        ));
    }
    body.replace("\n            ", "")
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
    fn new(id: u64, base: &[u8]) -> Self {
        let doc = EditingDoc::build(id, true);
        doc.load_state_v1(base).unwrap();
        let mut undo = doc.undo_manager();
        undo.set_capture_mode(UndoCaptureMode::Manual);
        Self { doc, undo }
    }

    fn read(&self, other: &Self) {
        self.doc.apply_update_v1(&other.state()).unwrap();
    }

    fn replica(id: u64, source: &EditingDoc) -> Self {
        let peer = Self::new(id, &source.encode_state_as_update_v1());
        peer.doc
            .retain_source(crate::identity::SourcePackage::Ready(
                source.source_index().unwrap(),
            ));
        *peer.doc.metadata.lock().unwrap() = source.source_metadata();
        peer
    }

    fn state(&self) -> Vec<u8> {
        self.doc.encode_state_as_update_v1()
    }
}

fn peers<const N: usize>(values: &[&str]) -> [Peer; N] {
    let base = seed(&package(values)).encode_state_as_update_v1();
    std::array::from_fn(|i| Peer::new(101 + i as u64, &base))
}

fn text(doc: &EditingDoc) -> String {
    let txn = doc.doc.transact();
    let story = crate::story_ref(&txn, BODY).unwrap();
    let mut line = String::new();
    for diff in story.diff(&txn, YChange::identity) {
        match diff.insert {
            Out::Any(Any::String(s)) => line.push_str(&s),
            Out::YMap(map) if !line.is_empty() && crate::is_pilcrow(&map, &txn) => break,
            _ => {}
        }
    }
    line
}

fn ranges(doc: &EditingDoc) -> Vec<(StoryRange, String)> {
    let mut at = 0;
    doc.paragraphs(BODY)
        .unwrap()
        .into_iter()
        .map(|para| {
            let end = at + utf16_len(&para.text);
            let value = para.text.rsplit_once('\t').unwrap().1;
            at = end + 1;
            let start = end - utf16_len(value);
            (StoryRange::new(BODY, start, end), value.to_owned())
        })
        .collect()
}

fn write(doc: &EditingDoc, values: &[&str]) -> usize {
    let changes: Vec<_> = ranges(doc)
        .into_iter()
        .zip(values)
        .map(|((range, _), value)| (range, value.to_string()))
        .collect();
    doc.write_page_numbers(&changes).unwrap()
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

fn marks(doc: &EditingDoc) -> Vec<(String, Stamp)> {
    let txn = doc.doc.transact();
    crate::story_ref(&txn, BODY)
        .unwrap()
        .diff(&txn, YChange::identity)
        .iter()
        .filter_map(|diff| {
            let stamp = number(diff)?.stamp;
            let Out::Any(Any::String(value)) = &diff.insert else {
                unreachable!()
            };
            Some((value.to_string(), stamp))
        })
        .collect()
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
    for _ in 0..4 {
        let state = peers[0].state();
        let others: Vec<_> = peers[1..].iter().map(Peer::state).collect();
        if others.iter().all(|other| *other == state) {
            for other in &peers[1..] {
                assert_eq!(text(&other.doc), text(&peers[0].doc));
            }
            return;
        }
        let merged = merge(std::iter::once(state).chain(others));
        for peer in peers {
            peer.doc.apply_update_v1(&merged).unwrap();
        }
    }
    for peer in &peers[1..] {
        assert_eq!(peer.state(), peers[0].state());
        assert_eq!(text(&peer.doc), text(&peers[0].doc));
    }
}

#[derive(Debug, Default, PartialEq)]
struct Line {
    text: String,
    digits: Attrs,
    pilcrow: Attrs,
}

fn lines(doc: &EditingDoc) -> Vec<Line> {
    let txn = doc.doc.transact();
    let story = crate::story_ref(&txn, BODY).unwrap();
    let mut lines = Vec::new();
    let mut line = Line::default();
    for diff in visible(&story, &txn) {
        let attrs = diff.attributes.map(|a| *a).unwrap_or_default();
        match diff.insert {
            Out::Any(Any::String(s)) => {
                if s.contains(|c: char| c.is_ascii_digit()) {
                    if line.text.contains(|c: char| c.is_ascii_digit()) {
                        assert_eq!(line.digits, attrs);
                    }
                    line.digits = attrs;
                }
                line.text.push_str(&s);
            }
            Out::YMap(map) if crate::is_pilcrow(&map, &txn) => {
                line.pilcrow = attrs;
                lines.push(std::mem::take(&mut line));
            }
            _ => {}
        }
    }
    lines
}

/// Every changed line saves as a patch of its source, which keeps its link and fields.
fn assert_patched(doc: &EditingDoc, lines: usize) {
    let plan = doc.paragraph_save_plan();
    let part = &plan.spliced_parts[0];
    assert!(part.legacy_paragraphs.is_empty(), "{part:?}");
    assert_eq!(part.paragraph_patches.len(), lines, "{part:?}");
}

#[test]
fn concurrent_linked_numbers_keep_their_runs_and_fields() {
    let source = seed(&linked(&["9"; 3], "", 3));
    let original = lines(&source);
    for line in &original[1..4] {
        assert!(line.digits.contains_key("hyperlink") && line.digits.contains_key("bold"));
    }
    for ids in [[101, 102], [102, 101]] {
        for ahead in [false, true] {
            for (undo, order) in TWO.iter().enumerate() {
                let mut group = ids.map(|id| Peer::replica(id, &source));
                let lower = usize::from(ids[0] > ids[1]);
                if ahead {
                    type_at(&group[lower].doc, 0, "h");
                    remove_initial(&group[lower].doc);
                }
                let values = ["12", "34"];
                for (peer, value) in group.iter().zip(values) {
                    assert_eq!(refresh(&peer.doc, value), 3);
                }
                let verify = |group: &[Peer], value: &str| {
                    settle(group);
                    for peer in group {
                        let doc = &peer.doc;
                        let actual = lines(doc);
                        for (line, old) in actual[1..4].iter().zip(&original[1..4]) {
                            assert_eq!(line.text, format!("Intro\t{value}"));
                            assert_eq!(line.digits, old.digits);
                            assert_eq!(line.pilcrow, old.pilcrow);
                        }
                        if value != "9" {
                            assert_patched(doc, 3);
                        }
                    }
                };
                let winner = if ahead { lower } else { 1 - lower };
                exchange(&group, order);
                verify(&group, values[winner]);
                assert!(group[undo].undo.undo());
                verify(&group, if undo == winner { "9" } else { values[winner] });
                let third = Peer::replica(103, &group[0].doc);
                assert_eq!(refresh(&third.doc, "56"), 3);
                let [a, b] = group;
                verify(&[a, b, third], "56");
            }
        }
    }
}

fn refresh(doc: &EditingDoc, value: &str) -> usize {
    let source = doc.source_index().unwrap();
    let mut contents = crate::page_references::Contents::new(&source);
    contents.sync(doc, 1);
    let changes = contents
        .references(doc)
        .unwrap()
        .settle(&doc.number_copy().unwrap(), |_, labels| {
            Some(vec![value.to_owned(); labels.len()])
        })
        .unwrap();
    doc.write_page_numbers(&changes).unwrap()
}

#[test]
fn undo_after_typing_inside_a_number_keeps_the_following_text() {
    for suffix in ["", " draft"] {
        let source = seed(&linked(&["3"], suffix, 1));
        let mut a = Peer::replica(101, &source);
        let at = a.doc.paragraph_mark_position("body:p0").unwrap().index + 8;
        let replace = |doc: &EditingDoc, start, end, value: &str| {
            let change = (StoryRange::new(BODY, start, end), value.to_owned());
            assert_eq!(doc.write_page_numbers(&[change]).unwrap(), 1);
        };
        let old = if suffix.is_empty() {
            assert_eq!(refresh(&a.doc, "12"), 1);
            type_at(&a.doc, at + 1, " draft");
            assert_eq!(refresh(&a.doc, "56"), 0);
            replace(&a.doc, at - 1, at + 1, "56");
            "12"
        } else {
            assert_eq!(refresh(&a.doc, "12"), 0);
            replace(&a.doc, at - 1, at, "12");
            "3"
        };
        let b = Peer::replica(102, &a.doc);
        type_at(&b.doc, at, "x");
        a.read(&b);
        assert!(a.undo.undo());
        let group = [a, b];
        settle(&group);
        let doc = &group[0].doc;
        assert_eq!(text(doc), format!("Intro\tx{old} draft"));
        assert_eq!(refresh(doc, "34"), 0);
        assert_eq!(text(doc), format!("Intro\tx{old} draft"));
        replace(doc, at, at + utf16_len(old), "34");
        settle(&group);
        assert_eq!(text(doc), "Intro\tx34 draft");
        // Text typed right behind a link stands outside it, which no patch writes.
        if !suffix.is_empty() {
            assert_patched(doc, 1);
        }
    }
}

#[test]
fn split_number_keeps_only_its_utf16_units_on_a_copy() {
    let [a] = peers(&["3"]);
    write(&a.doc, &["𝟙Ⅲ"]);
    type_at(&a.doc, 8, "x");
    let copy = a.doc.number_copy().unwrap();
    for doc in [&a.doc, &copy] {
        let txn = doc.doc.transact();
        let marked = super::ranges(&txn, BODY);
        assert_eq!(marked.values().next().unwrap(), &[6..8, 9..10]);
    }
}

#[test]
fn concurrent_refresh_keeps_the_writers_typing_inside_and_after_the_number() {
    let [a, b] = peers(&["3"]);
    write(&a.doc, &["12"]);
    b.read(&a);
    type_at(&a.doc, 7, "x");
    type_at(&a.doc, 9, "y");
    write(&b.doc, &["34"]);
    let group = [a, b];
    exchange(&group, &[0, 1]);
    settle(&group);
    assert_eq!(text(&group[0].doc), "Intro\t34xy");
}

#[test]
fn concurrent_plain_numbers_keep_a_suggested_paragraph_mark() {
    let source = seed(&package(&["9", "9"]));
    let ctx = EditCtx::local("Ann", "2026-01-02T00:00:00Z").suggesting();
    source
        .split_paragraph(&ctx, Position::new(BODY, 7), None)
        .unwrap();
    let original = lines(&source);
    assert!(original[0].pilcrow.contains_key(crate::INS));
    let group = [101, 102].map(|id| Peer::new(id, &source.encode_state_as_update_v1()));
    for (peer, value) in group.iter().zip(["12", "34"]) {
        let change = (StoryRange::new(BODY, 6, 7), value.to_owned());
        assert_eq!(peer.doc.write_page_numbers(&[change]).unwrap(), 1);
    }
    settle(&group);
    for peer in &group {
        let actual = lines(&peer.doc);
        assert_eq!(actual[0].text, "Intro\t34");
        assert_eq!(actual[0].pilcrow, original[0].pilcrow);
        assert_eq!(actual[1..], original[1..]);
    }
}

/// The next line starts bold, which a removal in front of it must not give to the marks between.
#[test]
fn removing_text_behind_an_unformatted_number_keeps_the_paragraph_marks() {
    let ctx = EditCtx::local("Ann", "2026-01-02T00:00:00Z");
    for indexed in [false, true] {
        for (suggested, value) in [(false, "12"), (true, "12"), (false, "iv"), (true, "iv")] {
            let doc = seed(&package(&["9", "9"]));
            type_at(&doc, 7, "x");
            for (index, len) in [(7, 1), (9, 5)] {
                let attrs = Attrs::from([(Arc::from("bold"), Any::Bool(true))]);
                let op = crate::RawOp::Format { index, len, attrs };
                doc.apply_raw_ops(BODY, vec![op], &ctx).unwrap();
            }
            let number = (StoryRange::new(BODY, 6, 7), value.to_owned());
            assert_eq!(doc.write_page_numbers(&[number]).unwrap(), 1);
            let before = lines(&doc);
            assert!(before.iter().all(|line| line.pilcrow.is_empty()));
            if indexed {
                assert!(doc.holds_only_text(BODY, 0, 1));
            }
            let x = StoryRange::new(BODY, 8, 9);
            if suggested {
                let suggesting = ctx.clone().suggesting();
                doc.delete_range(&suggesting, x.clone()).unwrap();
                doc.accept_change(&ctx, &crate::ChangeTarget::Range(x))
                    .unwrap();
            } else {
                doc.delete_range(&ctx, x).unwrap();
            }
            let after = lines(&doc);
            assert_eq!(after[0].text, format!("Intro\t{value}"));
            assert_eq!(after[0].pilcrow, before[0].pilcrow, "{indexed} {suggested}");
            assert_eq!(after[1], before[1]);
        }
    }
}

#[test]
fn pending_digits_block_refresh() {
    let ctx = EditCtx::local("Ann", "2026-01-02T00:00:00Z").suggesting();
    for marked in [false, true] {
        for insert in [false, true] {
            let doc = seed(&linked(&["19"], "", 1));
            if marked {
                assert_eq!(refresh(&doc, "12"), 1);
            }
            let end = doc.paragraph_mark_position("body:p1").unwrap().index;
            if insert {
                doc.insert_text(&ctx, Position::new(BODY, end), "7", FormatPolicy::Inherit)
                    .unwrap();
            } else {
                doc.delete_range(&ctx, StoryRange::new(BODY, end - 1, end))
                    .unwrap();
            }
            let before = doc.encode_state_as_update_v1();
            assert_eq!(refresh(&doc, "34"), 0);
            assert_eq!(doc.encode_state_as_update_v1(), before);
        }
    }
}

#[test]
fn deleting_the_last_bookmark_reveals_the_previous_target() {
    let doc = seed(&linked(&["9"], "", 2));
    let end = doc.story_len(BODY).unwrap();
    doc.remove_paragraph_records(BODY, end - 2, end).unwrap();
    assert_eq!(refresh(&doc, "12"), 1);
    assert_eq!(text(&doc), "Intro\t12");
}

#[test]
fn redo_skips_a_number_replaced_after_undo() {
    for next in [false, true] {
        let [mut a, b] = peers(&["9"]);
        write(&a.doc, &["12"]);
        if next {
            type_at(&a.doc, 0, "x");
            assert!(a.undo.undo());
        }
        assert!(a.undo.undo());
        b.read(&a);
        write(&b.doc, &["34"]);
        a.read(&b);
        assert_eq!(a.undo.redo(), next);
        assert_eq!(text(&a.doc), if next { "xIntro\t34" } else { "Intro\t34" });
    }
}

#[test]
fn undo_and_redo_skip_replaced_numbers_after_a_split_or_join() {
    let bytes = Package::new(
        "<w:p><w:r><w:t>Top</w:t></w:r></w:p>\
         <w:p><w:r><w:t>Intro</w:t><w:tab/><w:t>9</w:t></w:r></w:p>",
    )
    .bytes();
    let base = seed(&bytes).encode_state_as_update_v1();
    let ctx = EditCtx::local("", "");
    for redo in [false, true] {
        for split in [Some(2), Some(0), Some(5), None] {
            let mut a = Peer::new(101, &base);
            let b = Peer::new(102, &base);
            let write = |peer: &Peer, end, value: &str| {
                let change = (StoryRange::new(BODY, 10, end), value.to_owned());
                assert_eq!(peer.doc.write_page_numbers(&[change]).unwrap(), 1);
            };
            write(&a, 11, "12");
            if redo {
                assert!(a.undo.undo());
            }
            b.read(&a);
            write(&b, if redo { 11 } else { 12 }, "34");
            if let Some(offset) = split {
                b.doc
                    .split_paragraph(&ctx, Position::new(BODY, 4 + offset), None)
                    .unwrap();
            } else {
                b.doc
                    .merge_paragraphs(&ctx, "body:p1", crate::MergeDirection::Backward)
                    .unwrap();
            }
            let expected = b.doc.paragraphs(BODY).unwrap();
            let text: String = expected.iter().map(|p| p.text.as_str()).collect();
            assert_eq!(text, "TopIntro\t34");
            a.read(&b);
            if redo {
                assert!(!a.undo.redo());
            } else {
                assert!(a.undo.undo());
            }
            assert_eq!(a.doc.paragraphs(BODY).unwrap(), expected);
            b.read(&a);
            assert_eq!(b.doc.paragraphs(BODY).unwrap(), expected);
            assert_eq!(a.state(), b.state());
        }
    }
}

#[test]
fn joined_entries_undo_and_redo_only_the_number_still_replaced() {
    for redo in [false, true] {
        let [mut a, b] = peers(&["9", "8"]);
        assert_eq!(write(&a.doc, &["12", "13"]), 2);
        if redo {
            assert!(a.undo.undo());
        }
        b.read(&a);
        assert_eq!(write(&b.doc, &["34"]), 1);
        let first = &b.doc.paragraphs(BODY).unwrap()[0].para_id;
        b.doc
            .merge_paragraphs(
                &EditCtx::local("", ""),
                first,
                crate::MergeDirection::Forward,
            )
            .unwrap();
        a.read(&b);
        assert!(if redo { a.undo.redo() } else { a.undo.undo() });
        b.read(&a);
        let second = if redo { "13" } else { "8" };
        for peer in [&a, &b] {
            assert_eq!(text(&peer.doc), format!("Intro\t34Intro\t{second}"));
        }
        assert_eq!(a.state(), b.state());
    }
}

#[test]
fn undo_and_redo_keep_a_number_with_its_entry_through_a_split() {
    let [mut a, b] = peers(&["9"]);
    let ctx = EditCtx::local("", "");
    let entry = a.doc.paragraphs(BODY).unwrap()[0].para_id.clone();
    assert_eq!(write(&a.doc, &["12"]), 1);
    b.read(&a);
    let split = b
        .doc
        .split_paragraph(&ctx, Position::new(BODY, 2), None)
        .unwrap();
    a.read(&b);
    for (undo, value) in [(true, "9"), (false, "12"), (true, "9")] {
        assert!(if undo { a.undo.undo() } else { a.undo.redo() });
        b.read(&a);
        for peer in [&a, &b] {
            let line = &peer.doc.paragraphs(BODY).unwrap()[1];
            assert_eq!(line.para_id, split.second_para_id);
            assert_eq!(line.text, format!("tro\t{value}"));
        }
        assert_eq!(a.state(), b.state());
    }
    b.doc
        .merge_paragraphs(&ctx, &entry, crate::MergeDirection::Forward)
        .unwrap();
    a.read(&b);
    for peer in [&a, &b] {
        assert_eq!(text(&peer.doc), "Intro\t9");
        let marked = super::ranges(&peer.doc.doc.transact(), BODY);
        assert_eq!(marked[&entry].len(), 1);
        assert_eq!(marked[&entry][0], 6..7);
    }
}

#[test]
fn undo_of_a_superseded_refresh() {
    let [mut a, b] = peers(&["3"]);
    write(&a.doc, &["12"]);
    write(&b.doc, &["34"]);
    a.read(&b);
    assert_eq!(text(&a.doc), "Intro\t34");
    let before = marks(&a.doc);
    assert!(a.undo.undo());
    assert_eq!(text(&a.doc), "Intro\t34");
    assert_eq!(marks(&a.doc), before);
    a.undo.redo();
    assert_eq!(text(&a.doc), "Intro\t34");
    assert_eq!(marks(&a.doc), before);
    settle(&[a, b]);
}

#[test]
fn both_undo() {
    let [mut a, mut b] = peers(&["3"]);
    for peer in [&mut a, &mut b] {
        write(&peer.doc, &["12"]);
        assert!(peer.undo.undo());
    }
    let group = [a, b];
    settle(&group);
    assert_eq!(text(&group[0].doc), "Intro\t3");
}

#[test]
fn refresh_against_undo() {
    let [mut a, b] = peers(&["3"]);
    write(&a.doc, &["12"]);
    b.read(&a);
    write(&b.doc, &["34"]);
    assert!(a.undo.undo());
    let winner = if marks(&a.doc)[0].1 > marks(&b.doc)[0].1 {
        "Intro\t3"
    } else {
        "Intro\t34"
    };
    let group = [a, b];
    settle(&group);
    assert_eq!(text(&group[0].doc), winner);
}

#[test]
fn redo_uses_a_fresh_stamp() {
    let [mut a] = peers(&["3"]);
    write(&a.doc, &["12"]);
    write(&a.doc, &["34"]);
    let mut clock = marks(&a.doc)[0].1.0;
    for (undo, expected) in [(true, "12"), (true, "3"), (false, "12"), (false, "34")] {
        assert!(if undo { a.undo.undo() } else { a.undo.redo() });
        assert_eq!(text(&a.doc), format!("Intro\t{expected}"));
        let stamp = marks(&a.doc)[0].1;
        assert!(stamp.0 > clock);
        clock = stamp.0;
    }
}

#[test]
fn two_entries_choose_the_same_writer() {
    let group = peers::<2>(&["3", "4"]);
    assert_eq!(write(&group[0].doc, &["1234", "5"]), 2);
    assert_eq!(write(&group[1].doc, &["6", "789"]), 2);
    settle(&group);
    let values: Vec<_> = ranges(&group[0].doc).into_iter().map(|(_, v)| v).collect();
    assert_eq!(values, ["6", "789"]);
}

#[test]
fn undo_and_redo_preserve_a_superseded_entry() {
    let [mut a, b] = peers(&["3", "4"]);
    write(&a.doc, &["12", "13"]);
    b.read(&a);
    assert_eq!(write(&b.doc, &["34", "13"]), 1);
    a.read(&b);
    assert!(a.undo.undo());
    let values = |doc: &EditingDoc| {
        ranges(doc)
            .into_iter()
            .map(|(_, value)| value)
            .collect::<Vec<_>>()
    };
    assert_eq!(values(&a.doc), ["34", "4"]);
    assert!(a.undo.redo());
    assert_eq!(values(&a.doc), ["34", "13"]);
    settle(&[a, b]);
}

#[test]
fn copying_an_entry_leaves_the_mark_behind() {
    let [a] = peers(&["3"]);
    write(&a.doc, &["12"]);
    a.doc.create_story("copy", "", "Normal", "left").unwrap();
    for segment in a.doc.story_segments(BODY).unwrap() {
        assert!(!segment.attributes.contains_key(MARK));
        if let SegmentContent::Text(value) = segment.content {
            let end = a.doc.story_len("copy").unwrap() - 1;
            a.doc
                .insert_text(
                    &EditCtx::local("", ""),
                    Position::new("copy", end),
                    &value,
                    FormatPolicy::Explicit(segment.attributes),
                )
                .unwrap();
        }
    }
    assert_eq!(a.doc.paragraphs("copy").unwrap()[0].text, "Intro\t12");
    let txn = a.doc.doc.transact();
    let copy = crate::story_ref(&txn, "copy").unwrap();
    assert!(
        copy.diff(&txn, YChange::identity)
            .iter()
            .all(|d| number(d).is_none())
    );
}

#[test]
fn typing_inside_and_after_a_number() {
    for (at, typed) in [(7, "x"), (7, "!"), (8, "7"), (6, "x")] {
        let [a, b] = peers(&["3"]);
        write(&a.doc, &["12"]);
        write(&b.doc, &["34"]);
        type_at(&a.doc, at, typed);
        let marked: String = marks(&a.doc).into_iter().map(|(s, _)| s).collect();
        assert_eq!(marked, "12");
        a.read(&b);
        let value = text(&a.doc);
        assert_eq!(value.replace(typed, ""), "Intro\t34");
        let group = [a, b];
        settle(&group);
        assert_eq!(text(&group[0].doc).matches(typed).count(), 1);
        assert_eq!(text(&group[0].doc).replace(typed, ""), "Intro\t34");
    }
}

#[test]
fn numbers_touching_settled_text() {
    let bytes = Package::new("<w:p><w:r><w:t>Chapter1x</w:t></w:r></w:p>").bytes();
    let base = seed(&bytes).encode_state_as_update_v1();
    for (count, expected) in [(2, "Chapter34x"), (3, "Chapter56x")] {
        let group: Vec<_> = (0..count).map(|i| Peer::new(101 + i, &base)).collect();
        for (peer, number) in group.iter().zip(["12", "34", "56"]) {
            let change = (StoryRange::new(BODY, 7, 8), number.to_owned());
            assert_eq!(peer.doc.write_page_numbers(&[change]).unwrap(), 1);
        }
        settle(&group);
        assert_eq!(text(&group[0].doc), expected);
    }
}

#[test]
fn a_letter_typed_during_undo_survives_the_losing_digits() {
    let [mut a, b, c] = peers(&["10"]);
    write(&a.doc, &["12"]);
    assert!(a.undo.undo());
    type_at(&c.doc, 7, "x");
    b.doc
        .create_story("header", &"h".repeat(500), "Normal", "left")
        .unwrap();
    write(&b.doc, &["34"]);
    a.read(&c);
    a.read(&b);
    let group = [a, b, c];
    settle(&group);
    let value = text(&group[0].doc);
    assert_eq!(value.matches('x').count(), 1);
    assert_eq!(value.replace('x', ""), "Intro\t34");
}

#[test]
fn undo_restores_letters_without_a_number_mark() {
    let [mut a, b] = peers(&["3"]);
    write(&a.doc, &["17"]);
    b.read(&a);
    type_at(&a.doc, 7, "ab");
    write(&a.doc, &["5"]);
    assert!(a.undo.undo());
    assert_eq!(text(&a.doc), "Intro\t1ab7");
    let marked: String = marks(&a.doc).into_iter().map(|(s, _)| s).collect();
    assert_eq!(marked, "17");
    b.doc
        .create_story("header", &"h".repeat(500), "Normal", "left")
        .unwrap();
    write(&b.doc, &["34"]);
    let group = [a, b];
    settle(&group);
    let value = text(&group[0].doc);
    assert_eq!(value.matches("ab").count(), 1);
    assert_eq!(value, text(&group[1].doc));
}

#[test]
fn one_snapshot_per_story_per_write() {
    for count in [1, 300] {
        let [peer] = peers(&vec!["3"; count]);
        for value in ["12", "4"] {
            let changes: Vec<_> = ranges(&peer.doc)
                .into_iter()
                .map(|(range, _)| (range, value.to_owned()))
                .collect();
            crate::SNAPSHOT_DIFFS_BUILT.with(|reads| {
                reads.set(0);
                assert_eq!(peer.doc.write_page_numbers(&changes).unwrap(), count);
                assert_eq!(reads.get(), 1);
            });
        }
    }
}

#[test]
fn refresh_is_an_isolated_step() {
    for mode in [UndoCaptureMode::Auto, UndoCaptureMode::Manual] {
        let [mut a] = peers(&["3"]);
        a.undo.set_capture_mode(mode);
        type_at(&a.doc, 0, "a");
        assert_eq!(write(&a.doc, &["12"]), 1);
        assert_eq!(write(&a.doc, &["12"]), 0);
        type_at(&a.doc, 0, "b");
        assert_eq!(a.undo.undo_depth(), 3);
        for expected in ["aIntro\t12", "aIntro\t3", "Intro\t3"] {
            assert!(a.undo.undo());
            assert_eq!(text(&a.doc), expected);
        }
    }
}

#[test]
fn saved_bytes_after_undo_match_the_original() {
    let bytes = package(&["3"]);
    let doc = seed(&bytes);
    let before = doc.story_segments(BODY).unwrap();
    let canonical = crate::project_story(&doc, BODY).unwrap();
    let mut undo = doc.undo_manager();
    assert_eq!(write(&doc, &["12"]), 1);
    assert!(undo.undo());
    assert_eq!(doc.story_segments(BODY).unwrap(), before);
    assert_eq!(crate::project_story(&doc, BODY).unwrap(), canonical);
    assert_eq!(doc.save_docx().unwrap().bytes, bytes);
}

#[test]
fn the_saved_file_contains_no_mark() {
    let doc = seed(&package(&["3"]));
    assert_eq!(write(&doc, &["12"]), 1);
    let saved = doc.save_docx().unwrap().bytes;
    for (_, bytes) in ooxml_opc::unzip_parts(&saved).unwrap() {
        assert!(memchr::memmem::find(&bytes, MARK.as_bytes()).is_none());
    }
    assert_eq!(text(&seed(&saved)), "Intro\t12");
}

#[test]
fn opening_and_typing_without_marks_skip_the_scan() {
    SCANS.with(|count| count.set(0));
    let [mut a, b] = peers(&["3"]);
    type_at(&a.doc, 0, "h");
    b.read(&a);
    assert!(a.undo.undo());
    assert!(a.undo.redo());
    SCANS.with(|count| assert_eq!(count.get(), 0));
    write(&a.doc, &["12"]);
    b.read(&a);
    SCANS.with(|count| assert_eq!(count.get(), 1));
}

#[test]
fn each_integration_path_repairs_and_publishes_only_deletes() {
    let [a, b, c, local, d] = peers(&["3"]);
    for peer in [&a, &b, &c, &local] {
        write(&peer.doc, &["12"]);
    }
    let vector = d.doc.encode_state_vector_v1();
    write(&d.doc, &["34"]);
    let update = d.doc.encode_diff_v1(&vector).unwrap();
    let chunks = d.doc.encode_diff_chunks_v1(&vector, 32).unwrap();
    let published = Arc::new(Mutex::new(Vec::new()));
    let sink = Arc::clone(&published);
    let _subscription = a
        .doc
        .observe_update_v1(move |bytes, remote| {
            if !remote {
                sink.lock().unwrap().push(bytes.to_vec());
            }
        })
        .unwrap();
    a.doc.apply_update_chunks_v1(&chunks).unwrap();
    b.doc.apply_local_update_v1(&update).unwrap();
    c.doc.apply_host_update_v1(&update).unwrap();
    local
        .doc
        .apply_local_update_with_provenance(&update, &[])
        .unwrap();
    for peer in [&a, &b, &c, &local] {
        assert_eq!(text(&peer.doc), "Intro\t34");
    }
    let updates = published.lock().unwrap();
    assert!(!updates.is_empty());
    assert!(updates.iter().all(|bytes| bytes[0] == 0));
}

#[test]
fn undo_restores_each_run_and_clear_formatting_preserves_the_mark() {
    let doc = seed(&package(&["10"]));
    let ctx = EditCtx::local("", "");
    for (index, key) in [(6, "bold"), (7, "italic")] {
        doc.apply_raw_ops(
            BODY,
            vec![crate::RawOp::Format {
                index,
                len: 1,
                attrs: Attrs::from([(Arc::from(key), Any::Bool(true))]),
            }],
            &ctx,
        )
        .unwrap();
    }
    let before = doc.story_segments(BODY).unwrap();
    let mut undo = doc.undo_manager();
    write(&doc, &["123"]);
    assert!(doc.story_segments(BODY).unwrap().iter().any(|segment| {
        segment.content == SegmentContent::Text("123".into())
            && segment.attributes.get("bold") == Some(&Any::Bool(true))
    }));
    assert!(undo.undo());
    assert_eq!(doc.story_segments(BODY).unwrap(), before);
    let stamp = marks(&doc)[0].1;
    doc.clear_formatting(&ctx, StoryRange::new(BODY, 6, 8))
        .unwrap();
    assert!(marks(&doc).iter().all(|(_, next)| *next == stamp));
    let marked: String = marks(&doc).into_iter().map(|(value, _)| value).collect();
    assert_eq!(marked, "10");
}

#[test]
fn skips_fields_and_unchanged_entries() {
    let [a] = peers(&["3", "4"]);
    let before = a.state();
    assert_eq!(write(&a.doc, &["3", "4"]), 0);
    assert_eq!(a.state(), before);
    assert!(!a.undo.can_undo());
    let doc = EditingDoc::new(789);
    doc.create_story(BODY, "Intro\t", "Normal", "left").unwrap();
    doc.apply_raw_ops(
        BODY,
        vec![crate::RawOp::InsertEmbed {
            index: 6,
            kind: "field".into(),
            payload: vec![("modelKind".into(), Any::from("complexField"))],
            attrs: Attrs::new(),
        }],
        &EditCtx::local("", ""),
    )
    .unwrap();
    let before = doc.encode_state_as_update_v1();
    let request = [(StoryRange::new(BODY, 6, 7), "12".to_owned())];
    assert_eq!(doc.write_page_numbers(&request).unwrap(), 0);
    assert_eq!(doc.encode_state_as_update_v1(), before);
}

#[test]
fn a_partial_vector_cannot_lower_the_next_stamp() {
    let [a, b, c] = peers(&["3"]);
    c.doc
        .create_story("header", &"h".repeat(500), "Normal", "left")
        .unwrap();
    a.read(&c);
    let after = a.doc.encode_state_vector_v1();
    write(&a.doc, &["12"]);
    let update = a.doc.encode_diff_v1(&after).unwrap();
    let old = marks(&a.doc)[0].1;
    b.doc.apply_update_v1(&update).unwrap();
    assert_eq!(text(&b.doc), "Intro\t12");
    write(&b.doc, &["34"]);
    assert!(marks(&b.doc)[0].1 > old);
}

#[test]
fn an_edit_before_a_refresh_still_undoes_and_redoes() {
    let bytes = package(&["3"]);
    let doc = seed(&bytes);
    let mut undo = doc.undo_manager();
    undo.set_capture_mode(UndoCaptureMode::Manual);
    let mut peer = Peer { doc, undo };
    let end = ranges(&peer.doc)[0].0.end;
    type_at(&peer.doc, end, "9");
    write(&peer.doc, &["5"]);
    assert_eq!(text(&peer.doc), "Intro\t5");
    assert!(peer.undo.undo());
    assert_eq!(text(&peer.doc), "Intro\t39");
    assert!(peer.undo.undo());
    assert_eq!(text(&peer.doc), "Intro\t3");
    assert_eq!(peer.doc.save_docx().unwrap().bytes, bytes);
    assert!(peer.undo.redo());
    assert_eq!(text(&peer.doc), "Intro\t39");
    assert!(peer.undo.redo());
    assert_eq!(text(&peer.doc), "Intro\t5");
}

#[test]
fn two_refreshes_undo_to_the_source_and_redo_in_order() {
    let bytes = package(&["3"]);
    let doc = seed(&bytes);
    let mut undo = doc.undo_manager();
    for next in ["5", "7"] {
        assert_eq!(write(&doc, &[next]), 1);
        assert_eq!(text(&doc), format!("Intro\t{next}"));
    }
    for old in ["5", "3"] {
        assert!(undo.undo());
        assert_eq!(text(&doc), format!("Intro\t{old}"));
        assert_eq!(marks(&doc)[0].0, old);
    }
    assert!(!undo.can_undo());
    assert_eq!(doc.save_docx().unwrap().bytes, bytes);
    for next in ["5", "7"] {
        assert!(undo.redo());
        assert_eq!(text(&doc), format!("Intro\t{next}"));
        assert_eq!(marks(&doc)[0].0, next);
    }
}

#[test]
fn undoing_a_pasted_entry_removes_its_refreshed_number() {
    let bytes = package(&["3"]);
    let doc = seed(&bytes);
    let mut undo = doc.undo_manager();
    let entry = crate::ops::paragraph::ParagraphRecord {
        text: "Intro\t9".to_owned(),
        runs: Vec::new(),
        properties: Vec::new(),
        run: Vec::new(),
    };
    doc.insert_paragraph_records(BODY, 0, &[entry]).unwrap();
    assert_eq!(write(&doc, &["5", "3"]), 1);
    assert!(undo.undo());
    assert_eq!(text(&doc), "Intro\t9");
    assert!(undo.undo());
    assert_eq!(doc.paragraphs(BODY).unwrap().len(), 1);
    assert_eq!(text(&doc), "Intro\t3");
    assert_eq!(doc.story_len(BODY).unwrap(), 8);
    assert!(marks(&doc).is_empty());
    assert_eq!(doc.save_docx().unwrap().bytes, bytes);
}

struct Published {
    updates: Rc<RefCell<Vec<Vec<u8>>>>,
    _subscription: Subscription,
}

impl Published {
    fn observe(doc: &EditingDoc, require_closed: bool) -> Self {
        let updates = Rc::new(RefCell::new(Vec::new()));
        let sink = Rc::clone(&updates);
        let source = doc.doc.clone();
        let subscription = doc
            .observe_update_v1(move |update, remote| {
                assert!(!remote);
                if require_closed {
                    assert!(source.try_transact().is_ok());
                }
                sink.borrow_mut().push(update.to_vec());
            })
            .unwrap();
        Self {
            updates,
            _subscription: subscription,
        }
    }

    fn take(&self) -> Vec<Vec<u8>> {
        self.updates.take()
    }
}

#[test]
fn undo_and_redo_each_publish_one_complete_update() {
    let [mut a, b, c] = peers(&["3"]);
    write(&a.doc, &["5"]);
    write(&a.doc, &["7"]);
    b.read(&a);
    c.read(&a);
    let first = Published::observe(&a.doc, true);
    let second = Published::observe(&a.doc, true);
    for redo in [false, true] {
        let before = a.doc.encode_state_vector_v1();
        assert!(if redo { a.undo.redo() } else { a.undo.undo() });
        let updates = first.take();
        assert_eq!(updates.len(), 1);
        assert_eq!(updates, second.take());
        b.doc.apply_update_v1(&updates[0]).unwrap();
        let diff = a.doc.encode_diff_v1(&before).unwrap();
        c.doc.apply_update_v1(&diff).unwrap();
        assert_eq!(b.state(), c.state());
        assert_eq!(b.state(), a.state());
    }
}

#[test]
fn an_edit_from_a_subscriber_reaches_both_subscribers_after_the_pop() {
    let [mut a, b] = peers(&["3"]);
    write(&a.doc, &["5"]);
    b.read(&a);
    let doc = Rc::new(a.doc);
    let observer = Published::observe(&doc, true);
    let source = Rc::clone(&doc);
    let seen = Rc::new(RefCell::new(Vec::new()));
    let sink = Rc::clone(&seen);
    let _subscription = doc
        .observe_update_v1(move |update, remote| {
            assert!(!remote);
            sink.borrow_mut().push(update.to_vec());
            if sink.borrow().len() == 1 {
                type_at(&source, 0, "x");
            }
        })
        .unwrap();
    assert!(a.undo.undo());
    let updates = observer.take();
    assert_eq!(updates.len(), 2);
    assert_eq!(updates, seen.take());
    b.doc.apply_update_v1(&updates[0]).unwrap();
    assert_eq!(text(&b.doc), "Intro\t3");
    b.doc.apply_update_v1(&updates[1]).unwrap();
    assert_eq!(text(&b.doc), "xIntro\t3");
}

#[test]
fn redo_of_a_superseded_refresh_changes_no_text_and_holds_nothing_back() {
    let [mut a, b] = peers(&["3"]);
    write(&a.doc, &["12"]);
    write(&b.doc, &["34"]);
    a.read(&b);
    assert!(a.undo.undo());
    let observer = Published::observe(&a.doc, false);
    a.undo.redo();
    assert_eq!(text(&a.doc), "Intro\t34");
    assert!(observer.take().len() <= 1);
    type_at(&a.doc, 0, "x");
    assert_eq!(observer.take().len(), 1);
}

#[test]
fn an_ordinary_pop_above_a_refresh_publishes_immediately_after_close() {
    let [mut a] = peers(&["3"]);
    write(&a.doc, &["12"]);
    type_at(&a.doc, 0, "x");
    let observer = Published::observe(&a.doc, true);
    assert!(a.undo.undo());
    assert_eq!(observer.take().len(), 1);
    assert_eq!(text(&a.doc), "Intro\t12");
}

#[test]
fn undo_does_not_claim_a_winner_restored_by_the_same_client() {
    let [mut b, a] = peers(&["3"]);
    write(&b.doc, &["12"]);
    write(&a.doc, &["34"]);
    b.read(&a);
    assert_eq!(text(&b.doc), "Intro\t34");
    write(&b.doc, &["56"]);
    assert!(b.undo.undo());
    assert_eq!(text(&b.doc), "Intro\t34");
    let winner = marks(&b.doc);
    let (_, client) = winner[0].1;
    assert_eq!(client, b.doc.client_id());
    assert!(b.undo.undo());
    assert_eq!(text(&b.doc), "Intro\t34");
    assert_eq!(marks(&b.doc), winner);
    settle(&[a, b]);
}

fn remove_initial(doc: &EditingDoc) {
    doc.delete_range(&EditCtx::local("", ""), StoryRange::new(BODY, 0, 1))
        .unwrap();
}

#[test]
fn undo_skips_a_deleted_edit_above_a_refresh() {
    let [mut a, b] = peers(&["3"]);
    write(&a.doc, &["5"]);
    type_at(&a.doc, 0, "x");
    b.read(&a);
    remove_initial(&b.doc);
    a.read(&b);
    assert_eq!(a.undo.undo_depth(), 2);
    assert!(a.undo.undo());
    assert_eq!(text(&a.doc), "Intro\t3");
    assert_eq!(marks(&a.doc)[0].0, "3");
    assert!(a.undo.redo());
    assert_eq!(text(&a.doc), "Intro\t5");
    settle(&[a, b]);
}

#[test]
fn redo_skips_a_superseded_refresh_between_live_refreshes() {
    let [mut a, b] = peers(&["1", "2", "3"]);
    write(&a.doc, &["11", "2", "3"]);
    write(&a.doc, &["11", "22", "3"]);
    write(&a.doc, &["11", "22", "33"]);
    b.read(&a);
    write(&b.doc, &["11", "44", "33"]);
    a.read(&b);
    for _ in 0..3 {
        assert!(a.undo.undo());
    }
    let values = || {
        ranges(&a.doc)
            .into_iter()
            .map(|(_, v)| v)
            .collect::<Vec<_>>()
    };
    assert_eq!(values(), ["1", "44", "3"]);
    assert_eq!(a.undo.redo_depth(), 3);
    assert!(a.undo.redo());
    assert_eq!(values(), ["11", "44", "3"]);
    assert!(a.undo.redo());
    assert_eq!(values(), ["11", "44", "33"]);
    assert_eq!(a.undo.redo_depth(), 0);
    settle(&[a, b]);
}

#[test]
fn redo_skips_an_ordinary_deletion_and_a_superseded_refresh() {
    let [mut a, b] = peers(&["1", "2"]);
    remove_initial(&a.doc);
    write(&a.doc, &["11", "2"]);
    write(&a.doc, &["11", "22"]);
    b.read(&a);
    write(&b.doc, &["33", "22"]);
    a.read(&b);
    for _ in 0..3 {
        assert!(a.undo.undo());
    }
    b.read(&a);
    remove_initial(&b.doc);
    a.read(&b);
    assert_eq!(a.undo.redo_depth(), 3);
    assert!(a.undo.redo());
    assert_eq!(text(&a.doc), "ntro\t33");
    assert_eq!(ranges(&a.doc)[1].1, "22");
    assert_eq!(a.undo.redo_depth(), 0);
    settle(&[a, b]);
}

#[derive(Clone, Copy, Debug, PartialEq, Eq)]
enum Action {
    X,
    Y,
    Same,
    Undo,
    Redo,
    Inside,
    After,
    Delete,
    Heading,
}

use Action::*;

const ACTIONS: [Action; 9] = [X, Y, Same, Undo, Redo, Inside, After, Delete, Heading];
const TWO: [[usize; 2]; 2] = [[0, 1], [1, 0]];
const THREE: [[usize; 3]; 6] = [
    [0, 1, 2],
    [0, 2, 1],
    [1, 0, 2],
    [1, 2, 0],
    [2, 0, 1],
    [2, 1, 0],
];

fn first_number(line: &str) -> (StoryRange, &str) {
    let line = line.strip_suffix(" draft").unwrap_or(line);
    let (title, value) = line.split_once('\t').unwrap();
    let range = StoryRange::new(BODY, utf16_len(title) + 1, utf16_len(line));
    (range, value)
}

fn act(peer: &mut Peer, action: Action, typed: &str) {
    let doc = &peer.doc;
    let line = text(doc);
    let (range, value) = first_number(&line);
    let digits = !value.is_empty() && value.chars().all(|c| c.is_ascii_digit());
    match action {
        X | Y | Same if digits => {
            let next = match action {
                X => "12",
                Y => "34",
                _ => value,
            };
            let changed = doc.write_page_numbers(&[(range, next.to_owned())]).unwrap();
            assert_eq!(changed, usize::from(next != value));
        }
        Undo => {
            peer.undo.undo();
        }
        Redo => {
            peer.undo.redo();
        }
        Inside if range.end - range.start >= 2 => type_at(doc, range.start + 1, typed),
        After => type_at(doc, range.end, typed),
        Heading => type_at(doc, 0, "H"),
        Delete if digits => {
            doc.delete_range(&EditCtx::local("", ""), range).unwrap();
        }
        _ => {}
    }
}

fn merge(states: impl Iterator<Item = Vec<u8>>) -> Vec<u8> {
    let updates: Vec<_> = states
        .map(|bytes| Update::decode_v1(&bytes).unwrap())
        .collect();
    Update::merge_updates(updates).encode_v1()
}

struct Base {
    state: Vec<u8>,
    lines: Vec<Line>,
    suffix: &'static str,
}

fn bases() -> impl Iterator<Item = Base> {
    [(None, ""), (Some(104), ""), (Some(101), " draft")]
        .into_iter()
        .map(|(author, suffix)| {
            let first = if author.is_some() { "9" } else { "10" };
            let doc = seed(&linked(&[first, "9", "8"], suffix, 0));
            let mut state = doc.encode_state_as_update_v1();
            if let Some(id) = author {
                let peer = Peer::new(id, &state);
                let (range, _) = first_number(&text(&peer.doc));
                let change = (range, "10".to_owned());
                assert_eq!(peer.doc.write_page_numbers(&[change]).unwrap(), 1);
                state = peer.state();
            }
            Base {
                state,
                lines: lines(&doc),
                suffix,
            }
        })
}

fn check(doc: &EditingDoc, typed: &[usize], single: bool, base: Option<&Base>, look: bool) {
    let lines = lines(doc);
    let value = &lines[0].text;
    let suffix = base.map_or("", |base| base.suffix);
    let line = value.strip_suffix(suffix).unwrap();
    let (title, number) = line.split_once('\t').unwrap();
    assert_eq!(title.trim_start_matches('H'), "Intro");
    let digits = number.replace(['x', 'y', 'z'], "");
    assert!(digits.chars().all(|c| c.is_ascii_digit()), "{value}");
    if let Some(base) = base
        && look
    {
        assert_eq!(lines[0].pilcrow, base.lines[0].pilcrow);
        if !digits.is_empty() {
            assert_eq!(lines[0].digits, base.lines[0].digits);
        }
        assert_eq!(lines[1..], base.lines[1..]);
    }
    for (i, &count) in typed.iter().enumerate() {
        assert_eq!(value.matches(["x", "y", "z"][i]).count(), count, "{value}");
    }
    if single {
        assert!(matches!(digits.as_str(), "10" | "12" | "34"), "{value}");
    }
}

fn case(base: &Base, paths: &[&[Action]], order: &[usize]) {
    let mut group = Vec::new();
    let mut published = Vec::new();
    let observe = order[0] == 1 && paths.iter().any(|path| path.contains(&Undo));
    let mut typed = Vec::new();
    let mut headings = 0;
    for (i, path) in paths.iter().enumerate() {
        let mut peer = Peer::new(101 + i as u64, &base.state);
        let observer = observe.then(|| Published::observe(&peer.doc, false));
        let token = ["x", "y", "z"][i];
        for &action in *path {
            act(&mut peer, action, token);
        }
        if let Some(observer) = observer {
            published.push(observer.take());
        }
        let current = text(&peer.doc);
        headings += current.matches('H').count();
        typed.push(current.matches(token).count());
        group.push(peer);
    }
    let single = !paths.iter().any(|path| path.contains(&Delete));
    // Deleting the number beside another edit moves formatting without any update as well.
    let look = single;
    let merged = merge(order.iter().map(|&i| group[i].state()));
    let loaded = Peer::new(701, &merged);
    check(&loaded.doc, &typed, single, Some(base), look);
    assert_eq!(text(&loaded.doc).matches('H').count(), headings);
    if observe {
        for &source in order {
            for (i, peer) in group.iter().enumerate() {
                if i != source {
                    for update in &published[source] {
                        peer.doc.apply_update_v1(update).unwrap();
                    }
                }
            }
        }
    } else {
        exchange(&group, order);
    }
    settle(&group);
    check(&group[0].doc, &typed, single, Some(base), look);
    group.push(loaded);
    settle(&group);
    let doc = &group[0].doc;
    check(doc, &typed, single, Some(base), look);
    assert_eq!(text(doc).matches('H').count(), headings);
    let line = text(doc);
    let (range, value) = first_number(&line);
    if !value.is_empty() && value.chars().all(|c| c.is_ascii_digit()) {
        let vector = doc.encode_state_vector_v1();
        doc.write_page_numbers(&[(range, "56".into())]).unwrap();
        let update = doc.encode_diff_v1(&vector).unwrap();
        for peer in &group[1..] {
            peer.doc.apply_update_v1(&update).unwrap();
        }
        settle(&group);
        check(doc, &typed, false, Some(base), look);
        assert!(
            text(doc)
                .strip_suffix(base.suffix)
                .unwrap()
                .ends_with("\t56"),
            "{paths:?} {order:?}"
        );
    }
}

fn paths() -> Vec<Vec<Action>> {
    let mut paths = vec![vec![]];
    for first in ACTIONS {
        paths.push(vec![first]);
        paths.extend(ACTIONS.map(|second| vec![first, second]));
    }
    assert_eq!(paths.len(), 1 + 9 + 9 * 9);
    paths
}

fn distinct<'a>(base: &[u8], paths: &'a [Vec<Action>], i: usize) -> Vec<(&'a [Action], usize)> {
    let mut states = BTreeMap::new();
    for path in paths {
        let mut peer = Peer::new(101 + i as u64, base);
        for &action in path {
            act(&mut peer, action, ["x", "y", "z"][i]);
        }
        let key = (peer.state(), path.contains(&Delete));
        let (_, count) = states.entry(key).or_insert((path.as_slice(), 0));
        *count += 1;
    }
    states.into_values().collect()
}

fn embedded_value(doc: &EditingDoc) -> String {
    let segments = doc.story_segments(BODY).unwrap();
    let SegmentContent::OtherEmbed { payload, .. } = &segments[0].content else {
        panic!("missing field");
    };
    let Any::String(display) = &payload["displayText"] else {
        panic!("missing display text");
    };
    let Any::String(data) = &payload["fieldData"] else {
        panic!("missing field data");
    };
    let data: serde_json::Value = serde_json::from_str(data).unwrap();
    for runs in [&data["content"], &data["structuredResult"]["inline"]] {
        assert_eq!(runs[0]["content"][0]["text"], display.as_ref());
    }
    display.to_string()
}

fn write_field(peer: &Peer, value: &str) -> usize {
    let change = (StoryRange::new(BODY, 0, 1), value.to_owned());
    peer.doc.write_page_numbers(&[change]).unwrap()
}

fn field_actions(peer: &mut Peer, path: &[Action]) {
    for action in path {
        match action {
            X | Y => {
                write_field(peer, if *action == X { "12" } else { "34" });
            }
            Undo => {
                peer.undo.undo();
            }
            Redo => {
                peer.undo.redo();
            }
            _ => unreachable!(),
        }
    }
}

fn embedded_base() -> Vec<u8> {
    let bytes = Package::new(
        r#"<w:p><w:fldSimple w:instr="PAGEREF Silver"><w:r><w:t>99</w:t></w:r></w:fldSimple></w:p>"#,
    )
    .bytes();
    seed(&bytes).encode_state_as_update_v1()
}

#[test]
fn undo_publishes_the_restored_field_with_the_pop() {
    let base = embedded_base();
    let mut group = [Peer::new(102, &base), Peer::new(101, &base)];
    write_field(&group[0], "12");
    write_field(&group[1], "34");
    exchange(&group, &[0, 1]);
    assert_eq!(embedded_value(&group[0].doc), "12");
    let observer = Published::observe(&group[0].doc, true);
    assert!(group[0].undo.undo());
    let updates = observer.take();
    assert_eq!(updates.len(), 1);
    group[1].doc.apply_update_v1(&updates[0]).unwrap();
    assert_eq!(embedded_value(&group[1].doc), "99");
    assert_eq!(group[0].state(), group[1].state());
}

#[test]
fn embedded_interleavings() {
    let base = embedded_base();
    let mut paths = vec![vec![]];
    for first in [X, Y, Undo, Redo] {
        paths.push(vec![first]);
        paths.extend([X, Y, Undo, Redo].map(|second| vec![first, second]));
    }
    for ids in [[101, 102], [102, 101]] {
        for left in &paths {
            for right in &paths {
                for order in TWO {
                    for concurrent in [false, true] {
                        let mut group = ids.map(|id| Peer::new(id, &base));
                        if concurrent {
                            write_field(&group[0], "12");
                            write_field(&group[1], "34");
                            exchange(&group, &order);
                        }
                        field_actions(&mut group[0], left);
                        field_actions(&mut group[1], right);
                        exchange(&group, &order);
                        settle(&group);
                        let value = embedded_value(&group[0].doc);
                        assert!(matches!(value.as_str(), "99" | "12" | "34"));
                        assert_eq!(value, embedded_value(&group[1].doc));
                        assert_eq!(write_field(&group[0], "56"), 1);
                        settle(&group);
                        for peer in &group {
                            assert_eq!(embedded_value(&peer.doc), "56");
                        }
                    }
                }
            }
        }
    }
}

#[test]
fn interleavings() {
    let paths = paths();
    let histories = |base: Base| {
        let (mut runs, mut count) = (0, 0);
        let left = distinct(&base.state, &paths, 0);
        let right = distinct(&base.state, &paths, 1);
        for &(a, n) in &left {
            for &(b, m) in &right {
                for order in TWO {
                    case(&base, &[a, b], &order);
                    count += n * m;
                    runs += 1;
                }
            }
        }
        for path in &paths {
            for order in THREE {
                case(&base, &[&[X], &[Y], path], &order);
                case(&base, &[path, &[X, Undo], &[Y, X]], &order);
                count += 2;
                runs += 2;
            }
        }
        assert_eq!(runs, left.len() * right.len() * 2 + 91 * 12);
        (runs, count)
    };
    let (mut runs, mut count) = std::thread::scope(|scope| {
        let jobs: Vec<_> = bases()
            .map(|base| scope.spawn(move || histories(base)))
            .collect();
        jobs.into_iter().fold((0, 0), |(runs, count), job| {
            let done = job.join().unwrap();
            (runs + done.0, count + done.1)
        })
    });
    for order in THREE {
        let [a, b, c] = peers(&["3"]);
        write(&a.doc, &["12"]);
        write(&b.doc, &["34"]);
        c.read(&a);
        type_at(&c.doc, 8, "x");
        let mut group = [a, b, c];
        exchange(&group, &order);
        settle(&group);
        let result = text(&group[0].doc);
        assert_eq!(result.matches('x').count(), 1);
        assert_eq!(result.replace('x', ""), "Intro\t34");
        if order[0] < order[1] {
            assert!(group[2].undo.undo());
        } else {
            let at = result.find('x').unwrap() as u32;
            group[2]
                .doc
                .delete_range(&EditCtx::local("", ""), StoryRange::new(BODY, at, at + 1))
                .unwrap();
        }
        settle(&group);
        assert_eq!(text(&group[0].doc), "Intro\t34");
        count += 1;
        runs += 1;
    }
    println!("{runs} runs covering {count} interleavings");
    assert_eq!(count, 3 * (91 * 91 * 2 + 91 * 12) + 6);
}

#[test]
fn two_rounds() {
    let base = seed(&package(&["10"])).encode_state_as_update_v1();
    let mut count = 0;
    for initial in [X, Y, Same] {
        for next in ACTIONS {
            for order in THREE {
                let mut group: [Peer; 3] =
                    std::array::from_fn(|i| Peer::new(101 + i as u64, &base));
                act(&mut group[0], initial, "x");
                act(&mut group[1], Y, "y");
                act(&mut group[2], X, "z");
                group[0].read(&group[1]);
                act(&mut group[0], next, "x");
                let typed = [text(&group[0].doc).matches('x').count()];
                exchange(&group, &order);
                settle(&group);
                let doc = &group[0].doc;
                check(doc, &typed, next != Delete, None, false);
                if typed[0] == 0 && !text(doc).ends_with('\t') {
                    write(doc, &["56"]);
                    settle(&group);
                    assert!(text(doc).ends_with("\t56"));
                }
                count += 1;
            }
        }
    }
    println!("{count} two-round interleavings");
    assert_eq!(count, 3 * 9 * 6);
}

#[test]
#[ignore = "exhaustive three-way Cartesian product"]
fn all_three_way_histories() {
    for base in bases() {
        three_way_histories(&base);
    }
}

fn three_way_histories(base: &Base) {
    let paths = paths();
    let left = distinct(&base.state, &paths, 0);
    let middle = distinct(&base.state, &paths, 1);
    let right = distinct(&base.state, &paths, 2);
    let threads = std::thread::available_parallelism().map_or(4, usize::from);
    let part = |left: &[(&[Action], usize)]| {
        let (mut runs, mut count) = (0, 0);
        for &(a, n) in left {
            for &(b, m) in &middle {
                for &(c, k) in &right {
                    for order in THREE {
                        case(base, &[a, b, c], &order);
                        count += n * m * k;
                        runs += 1;
                    }
                }
            }
        }
        (runs, count)
    };
    let (runs, count) = std::thread::scope(|scope| {
        let parts: Vec<_> = left
            .chunks(left.len().div_ceil(threads))
            .map(|left| {
                scope.spawn({
                    let part = &part;
                    move || part(left)
                })
            })
            .collect();
        parts.into_iter().fold((0, 0), |(runs, count), part| {
            let done = part.join().unwrap();
            (runs + done.0, count + done.1)
        })
    });
    println!("{runs} runs covering {count} independent interleavings");
    assert_eq!(runs, left.len() * middle.len() * right.len() * 6);
    assert_eq!(count, 91 * 91 * 91 * 6);
}
