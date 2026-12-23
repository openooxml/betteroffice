//! Two people take turns on the same contents lines and read each other in between or not:
//! every line keeps exactly one of its own numbers.

use super::*;
use crate::MergeDirection;
use crate::page_references::Contents;

/// Source, first and second value. No two lines share a digit, so each digit tells its line.
const VALUES: [[&str; 3]; 3] = [["1", "22", "333"], ["4", "55", "666"], ["7", "7", "7"]];

#[derive(Clone, Copy, Debug, PartialEq)]
enum Spot {
    Line,
    Title,
    Tab,
    Number,
    Inside,
    After,
}

#[derive(Clone, Copy, Debug, PartialEq)]
enum Move {
    First,
    Second,
    /// The second value for the first line only.
    Alone,
    Undo,
    Redo,
    Enter(Spot),
    Type(&'static str, Spot),
    Join,
    JoinBack,
    CutTab,
}

use Move::{Alone, CutTab, Enter, First, Join, JoinBack, Second, Type};
type Path = Vec<Move>;

struct Numbers {
    contents: Contents,
    epoch: u64,
}

impl Numbers {
    fn new(source: &EditingDoc) -> Self {
        Self {
            contents: Contents::new(&source.source_index().unwrap()),
            epoch: 0,
        }
    }

    fn update(&mut self, doc: &EditingDoc, action: Move) {
        self.epoch += 1;
        self.contents.sync(doc, self.epoch);
        let next = |label: &String| {
            let line = VALUES
                .iter()
                .position(|values| values.concat().contains(&label[..1]))
                .unwrap();
            match action {
                First => VALUES[line][1].to_owned(),
                Alone if line > 0 => label.clone(),
                _ => VALUES[line][2].to_owned(),
            }
        };
        let changes = self
            .contents
            .references(doc)
            .unwrap()
            .settle(&doc.number_copy().unwrap(), |_, labels| {
                Some(labels.iter().map(next).collect())
            })
            .unwrap();
        doc.write_page_numbers(&changes).unwrap();
    }
}

/// One character per unit of the story.
fn view(doc: &EditingDoc) -> String {
    let txn = doc.doc.transact();
    let story = crate::story_ref(&txn, BODY).unwrap();
    let mut view = String::new();
    for diff in story.diff(&txn, YChange::identity) {
        match diff.insert {
            Out::Any(Any::String(text)) => view.push_str(&text),
            Out::YMap(map) if crate::is_pilcrow(&map, &txn) => view.push('\n'),
            _ => view.push('_'),
        }
    }
    assert!(view.is_ascii());
    view
}

fn act(peer: &mut Peer, action: Move, numbers: &mut Numbers) {
    let ctx = EditCtx::local("", "");
    let doc = &peer.doc;
    match action {
        First | Second | Alone => {
            numbers.update(doc, action);
            return;
        }
        Move::Undo => {
            peer.undo.undo();
            return;
        }
        Move::Redo => {
            peer.undo.redo();
            return;
        }
        _ => {}
    }
    let view = view(doc);
    let own = |c: char| VALUES[0].concat().contains(c);
    let (Some(start), Some(end)) = (view.find(own), view.rfind(own)) else {
        return;
    };
    let tab = view[..start].rfind('\t');
    let at = |spot| {
        Some(match spot {
            Spot::Line => view.find('I')?,
            Spot::Title => view.find('I')? + 2,
            Spot::Tab => tab?,
            Spot::Number => start,
            Spot::Inside if start < end => start + 1,
            Spot::Inside => return None,
            Spot::After => end + 1,
        } as u32)
    };
    let id = || {
        let line = view[..start].matches('\n').count();
        doc.paragraphs(BODY).unwrap()[line].para_id.clone()
    };
    match action {
        Enter(spot) => {
            if let Some(at) = at(spot) {
                doc.split_paragraph(&ctx, Position::new(BODY, at), None)
                    .unwrap();
            }
        }
        Type(text, spot) => {
            if let Some(at) = at(spot) {
                type_at(doc, at, text);
            }
        }
        Join | JoinBack => {
            let direction = if action == Join {
                MergeDirection::Forward
            } else {
                MergeDirection::Backward
            };
            // Nothing to join at either end of the document.
            doc.merge_paragraphs(&ctx, &id(), direction).ok();
        }
        CutTab => {
            if let Some(tab) = tab {
                let range = StoryRange::new(BODY, tab as u32, tab as u32 + 1);
                doc.delete_range(&ctx, range).unwrap();
            }
        }
        _ => unreachable!(),
    }
}

fn fault(view: &str) -> Option<&'static str> {
    let text = view.replace(['\t', '\n', '_', 'x', 'T'], "");
    let numbers: Vec<_> = text.split("Intro").collect();
    if numbers.len() != 4 || !numbers[0].is_empty() {
        return Some("title");
    }
    numbers[1..]
        .iter()
        .zip(VALUES)
        .find_map(|(number, values)| {
            if number.is_empty() {
                Some("lost")
            } else if !values.contains(number) {
                Some("doubled")
            } else {
                None
            }
        })
}

fn person(id: u64, state: &[u8], source: &EditingDoc) -> Peer {
    let peer = Peer::new(id, state);
    peer.doc
        .retain_source(crate::identity::SourcePackage::Ready(
            source.source_index().unwrap(),
        ));
    *peer.doc.metadata.lock().unwrap() = source.source_metadata();
    peer
}

/// Both read each other until nothing is left to repair, and then show the same.
fn agree(people: &[Peer; 2]) {
    for _ in 0..3 {
        people[0].read(&people[1]);
        people[1].read(&people[0]);
    }
    let [left, right] = people.each_ref().map(|peer| {
        let txn = peer.doc.doc.transact();
        let story = crate::story_ref(&txn, BODY).unwrap();
        let shown = story.diff(&txn, YChange::identity).into_iter();
        let shown: Vec<_> = shown
            .map(|diff| (crate::out_len(&diff.insert), diff.attributes))
            .collect();
        (shown, txn.state_vector())
    });
    assert_eq!(left, right);
    assert_eq!(view(&people[0].doc), view(&people[1].doc));
}

/// The first wrong text, after which turn and why.
fn history(
    (source, state): (&EditingDoc, &[u8]),
    turns: [&[Move]; 4],
    reads: [bool; 3],
    swap: bool,
    numbers: &mut Numbers,
) -> Option<(&'static str, usize, String)> {
    let ids = if swap { [102, 101] } else { [101, 102] };
    let mut people = ids.map(|id| person(id, state, source));
    for (i, turn) in turns.iter().enumerate() {
        let who = i % 2;
        if i > 0 && reads[i - 1] {
            people[who].read(&people[1 - who]);
        }
        for &action in *turn {
            act(&mut people[who], action, numbers);
        }
        let now = view(&people[who].doc);
        if let Some(kind) = fault(&now) {
            return Some((kind, i, now));
        }
    }
    let typed = view(&people[1].doc);
    agree(&people);
    let now = view(&people[0].doc);
    let kept = |c: char| now.matches(c).count() == typed.matches(c).count();
    let kind = fault(&now).or_else(|| {
        (!['\t', '\n', 'x'].into_iter().all(kept)).then_some("typed text or structure")
    })?;
    Some((kind, 4, now))
}

fn structure() -> Vec<Move> {
    let lines = [Spot::Line, Spot::Title, Spot::Tab].map(Enter);
    let around = [Spot::Number, Spot::Inside, Spot::After];
    let typed = ["\t", "x"].map(|text| around.map(|spot| Type(text, spot)));
    [&lines[..], &around.map(Enter), typed.as_flattened()]
        .concat()
        .into_iter()
        .chain([Join, JoinBack, CutTab])
        .collect()
}

fn run(all: bool) {
    let bold = contents(&["1", "4", "7"], "", 3);
    let plain = bold.replace("<w:rPr><w:b/></w:rPr>", "");
    let files = [bold, plain].map(|body| {
        let bytes = Package::new(&body).bytes();
        (states(&bytes), bytes)
    });
    let (undo, redo) = (Move::Undo, Move::Redo);
    let begin = [
        vec![],
        vec![First],
        vec![First, undo],
        vec![First, undo, redo],
        vec![First, Second, undo],
    ];
    let mut second: Vec<(Path, bool)> = Vec::new();
    for one in structure() {
        second.push((vec![one], true));
        if all {
            for path in [
                vec![one, undo],
                vec![one, undo, redo],
                vec![one, Alone],
                vec![Alone, one],
                vec![one, Second],
                vec![Second, one],
            ] {
                second.push((path, true));
            }
            second.extend(structure().into_iter().map(|two| (vec![one, two], false)));
        }
    }
    for path in [vec![First], vec![Second], vec![Alone], vec![Second, undo]] {
        second.push((path, true));
    }
    let third = [
        vec![undo],
        vec![redo],
        vec![undo, redo],
        vec![redo, undo],
        vec![undo, undo],
        vec![Second],
        vec![undo, Second],
        vec![Alone, undo],
        vec![Second, undo, undo],
    ];
    let last = [
        vec![],
        vec![Second],
        vec![undo],
        vec![undo, redo],
        vec![redo],
    ];
    let last = if all { &last[..] } else { &last[..1] };
    let part = |second: &[(Path, bool)]| {
        let mut faults = BTreeMap::new();
        let mut count = 0;
        for (state, bytes) in files
            .iter()
            .flat_map(|(states, bytes)| states.iter().map(move |state| (state, bytes)))
        {
            let source = seed(bytes);
            let mut numbers = Numbers::new(&source);
            for ((two, long), one, three) in second
                .iter()
                .flat_map(|two| begin.iter().map(move |one| (two, one)))
                .flat_map(|(two, one)| third.iter().map(move |three| (two, one, three)))
            {
                for four in if *long { last } else { &last[..1] } {
                    for bits in 0..16 {
                        let reads = [bits & 1 > 0, bits & 2 > 0, bits & 4 > 0];
                        if one.is_empty() && reads[0]
                            || four.is_empty() && reads[2]
                            || !all && !(reads[0] && reads[1]) && !one.is_empty()
                        {
                            continue;
                        }
                        count += 1;
                        let turns = [&one[..], &two[..], &three[..], &four[..]];
                        let found =
                            history((&source, state), turns, reads, bits & 8 > 0, &mut numbers);
                        if let Some((kind, turn, view)) = found {
                            let length: usize = turns.iter().map(|turn| turn.len()).sum();
                            let example = format!("{turns:?} read {reads:?} at {turn}: {view:?}");
                            let key = (kind, format!("{:?} then {three:?}", two));
                            let seen = faults.entry(key).or_insert((0, length, example.clone()));
                            seen.0 += 1;
                            if length < seen.1 {
                                (seen.1, seen.2) = (length, example);
                            }
                        }
                    }
                }
            }
        }
        (count, faults)
    };
    let threads = std::thread::available_parallelism().map_or(4, usize::from);
    let (mut count, mut faults) = (0, BTreeMap::new());
    std::thread::scope(|scope| {
        let parts: Vec<_> = (0..threads)
            .map(|i| {
                let paths: Vec<_> = second.iter().skip(i).step_by(threads).cloned().collect();
                let part = &part;
                scope.spawn(move || part(&paths))
            })
            .collect();
        for part in parts {
            let (runs, found) = part.join().unwrap();
            count += runs;
            faults.extend(found);
        }
    });
    let failed: usize = faults.values().map(|(n, ..)| n).sum();
    println!("{count} turn histories, {failed} with a wrong text");
    let mut shown: Vec<_> = faults.iter().collect();
    shown.sort_by_key(|(key, (n, length, _))| (key.0, *length, std::cmp::Reverse(*n)));
    for ((kind, moves), (n, _, example)) in shown {
        println!("FAULT {kind} x{n} {moves} | {example}");
    }
    assert_eq!(failed, 0);
}

/// The file as it is, and with the numbers a third person has updated before.
fn states(bytes: &[u8]) -> [Vec<u8>; 2] {
    let source = seed(bytes);
    let state = source.encode_state_as_update_v1();
    let updated = person(104, &state, &source);
    Numbers::new(&source).update(&updated.doc, Second);
    assert!(view(&updated.doc).contains("Intro\t333\nIntro\t666\nIntro\t7\n"));
    [state, updated.state()]
}

#[test]
fn turns_with_one_edit_of_the_line() {
    run(false);
}

#[test]
#[ignore = "exhaustive turns with two edits of the line"]
fn all_turns() {
    run(true);
}
