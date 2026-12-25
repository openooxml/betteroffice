//! Two people take turns on the same contents lines and read each other in between or not:
//! every line keeps exactly one number of its own, and an update leaves no old number unnamed.

use std::collections::BTreeMap;

use super::*;
use crate::MergeDirection;

/// Source, first and second value. No two lines share a digit, so each digit tells its line.
const VALUES: [[&str; 3]; 3] = [["12", "3", "231"], ["45", "6", "564"], ["77", "77", "77"]];
const TITLES: [&str; 3] = ["Intro", "Ideas", "Items"];

#[derive(Clone, Copy, Debug, PartialEq)]
enum Spot {
    Line,
    Title,
    Tab,
    Number,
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
    CutNumber,
    /// Deletes these whole lines.
    Drop(usize, usize, Way),
}

#[derive(Clone, Copy, Debug, PartialEq)]
enum Way {
    /// From the start of the first line to the start of the line behind.
    ToNext,
    /// From the end of the line in front to the end of the last line.
    FromPrevious,
    /// Empties them and presses Backspace in the line behind.
    Backspace,
}

use Move::{Alone, CutNumber, CutTab, Enter, First, Join, JoinBack, Second, Type};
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

    /// The fault of an update, if it has one.
    fn update(&mut self, doc: &EditingDoc, action: Move) -> Option<&'static str> {
        self.epoch += 1;
        self.contents.sync(doc, self.epoch);
        let refs = self.contents.references(doc).unwrap();
        let headings = doc.paragraphs(BODY).unwrap();
        let first = headings.len() - TITLES.len();
        let lines: Vec<_> = refs
            .headings()
            .map(|id| headings.iter().position(|p| p.para_id == id).unwrap() - first)
            .collect();
        let next = |(label, &line): (&String, &usize)| match action {
            First => VALUES[line][1].to_owned(),
            Alone if line > 0 => label.clone(),
            _ => VALUES[line][2].to_owned(),
        };
        let changes = refs.settle(&doc.number_copy().unwrap(), |_, labels| {
            Some(labels.iter().zip(&lines).map(next).collect())
        });
        let Some(changes) = changes else {
            return Some("refused");
        };
        if doc.write_page_numbers(&changes) != changes.len() {
            return Some("refused");
        }
        let current = |number: &str| match action {
            First => VALUES.iter().any(|own| own[1] == number),
            Alone => number == VALUES[0][2] || !VALUES[0].contains(&number),
            _ => VALUES.iter().any(|own| own[2] == number),
        };
        let view = view(doc);
        let mut named = refs.skipped();
        let mut at = 0;
        for line in view.text.split('\n') {
            let numbers = view.numbers.range(at..at + line.len());
            let old = numbers.clone().any(|(_, number)| !current(number));
            let text = numbers.fold(line.to_owned(), |text, (_, number)| {
                text.replacen('#', number, 1)
            });
            let place = named.iter().position(|name| *name == text);
            if old && place.is_none() {
                return Some("old and not named");
            }
            if let Some(place) = place {
                named.remove(place);
                if !old && line.contains('#') {
                    return Some("named and current");
                }
            }
            at += line.len() + 1;
        }
        (!named.is_empty()).then_some("named and gone")
    }
}

/// One character per unit of the story, `#` for a number, and the numbers by their place.
#[derive(Clone, Debug, PartialEq)]
struct View {
    text: String,
    numbers: BTreeMap<usize, String>,
}

fn view(doc: &EditingDoc) -> View {
    let txn = doc.doc.transact();
    let story = crate::story_ref(&txn, BODY).unwrap();
    let mut text = String::new();
    let mut numbers = BTreeMap::new();
    for diff in story.diff(&txn, YChange::identity) {
        match diff.insert {
            Out::Any(Any::String(value)) => text.push_str(&value),
            Out::YMap(map) if crate::is_pilcrow(&map, &txn) => text.push('\n'),
            Out::YMap(map)
                if crate::map_string(&map, &txn, "fieldType").as_deref() == Some("PAGEREF")
                    || !map.contains_key(&txn, KIND_KEY) =>
            {
                let shown = crate::map_string(&map, &txn, "displayText").unwrap_or_default();
                numbers.insert(text.len(), shown);
                text.push('#');
            }
            _ => text.push('_'),
        }
    }
    assert!(text.is_ascii());
    View { text, numbers }
}

/// The fault of the action, if it has one.
fn act(peer: &mut Peer, action: Move, numbers: &mut Numbers) -> Option<&'static str> {
    let ctx = EditCtx::local("", "");
    let doc = &peer.doc;
    match action {
        First | Second | Alone => {
            return numbers.update(doc, action);
        }
        Move::Undo => {
            peer.undo.undo();
            return None;
        }
        Move::Redo => {
            peer.undo.redo();
            return None;
        }
        _ => {}
    }
    let View {
        text: view,
        numbers: shown,
    } = view(doc);
    if let Move::Drop(from, to, how) = action {
        let (Some(first), Some(last)) = (view.find(TITLES[from]), view.find(TITLES[to])) else {
            return None;
        };
        let start = view[..first].rfind('\n').map_or(0, |at| at + 1);
        let mut end = last + view[last..].find('\n').unwrap();
        // A number that Enter moved to a line of its own goes with its title.
        let after = end + 1 + view[end + 1..].find('\n').unwrap();
        if !view[last..end].contains('#') && matches!(&view[end + 1..after], "#" | "\t#") {
            end = after;
        }
        let cut = match how {
            Way::FromPrevious if start == 0 => return None,
            Way::ToNext => start..end + 1,
            Way::FromPrevious => start - 1..end,
            Way::Backspace => start..end,
        };
        let range = StoryRange::new(BODY, cut.start as u32, cut.end as u32);
        doc.delete_range(&ctx, range).unwrap();
        if how == Way::Backspace {
            // Two undo steps, as after a short pause.
            peer.undo.add_undo_barrier();
            let line = view[..start].matches('\n').count() + 1;
            let next = doc.paragraphs(BODY).unwrap()[line].para_id.clone();
            doc.merge_paragraphs(&ctx, &next, MergeDirection::Backward)
                .unwrap();
        }
        return None;
    }
    let own = |(_, number): &(&usize, &String)| VALUES[0].contains(&number.as_str());
    let (&start, _) = shown.iter().find(own)?;
    let tab = view[..start].rfind('\t');
    let at = |spot| {
        Some(match spot {
            Spot::Line => view.find(TITLES[0])?,
            Spot::Title => view.find(TITLES[0])? + 2,
            Spot::Tab => tab?,
            Spot::Number => start,
            Spot::After => start + 1,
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
        CutTab | CutNumber => {
            let at = if action == CutTab { tab } else { Some(start) };
            if let Some(at) = at {
                let range = StoryRange::new(BODY, at as u32, at as u32 + 1);
                doc.delete_range(&ctx, range).unwrap();
            }
        }
        _ => unreachable!(),
    }
    None
}

/// Every line that is left shows one number, and one of its own; without its number if `cut`.
fn fault(view: &View, cut: bool) -> Option<&'static str> {
    let numbers = view.numbers.values().map(String::as_str);
    if numbers.clone().any(str::is_empty) {
        return Some("empty");
    }
    let text = view.text.replace(['\t', '\n', '_', 'x', 'T'], "");
    let mut entries = text.split('I');
    if entries.next() != Some("") {
        return Some("number without a line");
    }
    let mut numbers = numbers;
    entries.find_map(|entry| {
        let title = entry.trim_end_matches('#');
        let Some(line) = TITLES.iter().position(|own| own[1..] == *title) else {
            return Some("title");
        };
        match entry.len() - title.len() {
            0 => (!cut || line > 0).then_some("lost"),
            1 => (!VALUES[line].contains(&numbers.next()?)).then_some("wrong"),
            _ => Some("doubled"),
        }
    })
}

/// All that is not the text of a number.
fn outside(peer: &Peer) -> String {
    view(&peer.doc).text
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

/// The first fault, after which turn and with which text.
fn history(
    (source, state): (&EditingDoc, &[u8]),
    turns: [&[Move]; 4],
    reads: [bool; 3],
    swap: bool,
    numbers: &mut Numbers,
) -> Option<(&'static str, usize, View)> {
    let cut = turns.iter().any(|turn| turn.contains(&CutNumber));
    let ids = if swap { [102, 101] } else { [101, 102] };
    let mut people = ids.map(|id| Peer::new(id, state, source));
    for (i, turn) in turns.iter().enumerate() {
        let who = i % 2;
        // Only the second person edits the text between the numbers.
        let text = outside(&people[1]);
        if i > 0 && reads[i - 1] {
            people[who].read(&people[1 - who]);
            if outside(&people[who]) != text {
                return Some(("text", i, view(&people[who].doc)));
            }
        }
        for &action in *turn {
            let text = outside(&people[who]);
            let found = act(&mut people[who], action, numbers);
            let of_numbers = who == 0 || matches!(action, First | Second | Alone);
            let moved = (of_numbers && outside(&people[who]) != text).then_some("text");
            if let Some(kind) = found.or(moved) {
                return Some((kind, i, view(&people[who].doc)));
            }
        }
        let now = view(&people[who].doc);
        if let Some(kind) = fault(&now, cut) {
            return Some((kind, i, now));
        }
    }
    let text = outside(&people[1]);
    agree(&people);
    let now = view(&people[0].doc);
    let moved = (outside(&people[0]) != text).then_some("text");
    let kind = moved.or_else(|| fault(&now, cut)).or_else(|| {
        let found = numbers.update(&people[0].doc, Second);
        agree(&people);
        found.or_else(|| fault(&view(&people[1].doc), cut))
    })?;
    Some((kind, 4, view(&people[0].doc)))
}

fn structure() -> Vec<Move> {
    let lines = [Spot::Line, Spot::Title, Spot::Tab].map(Enter);
    let around = [Spot::Number, Spot::After];
    let typed = ["\t", "x"].map(|text| around.map(|spot| Type(text, spot)));
    [&lines[..], &around.map(Enter), typed.as_flattened()]
        .concat()
        .into_iter()
        .chain([Join, JoinBack, CutTab, CutNumber])
        .chain(
            [(0, 0), (1, 1), (2, 2), (0, 1), (1, 2)]
                .into_iter()
                .flat_map(|(from, to)| {
                    [Way::ToNext, Way::FromPrevious, Way::Backspace]
                        .map(|way| Move::Drop(from, to, way))
                }),
        )
        .collect()
}

fn lines() -> String {
    let body = contents(&VALUES.map(|own| own[0]), 3);
    let body = TITLES.iter().fold(body, |body, title| {
        body.replacen("<w:t>Intro</w:t>", &format!("<w:t>{title} </w:t>"), 1)
    });
    body.replace(" </w:t>", "</w:t>")
}

fn run(all: bool) {
    let bold = lines();
    let plain = bold.replace("<w:rPr><w:b/></w:rPr>", "");
    let unlinked = unlinked(&bold, false, false);
    let files = [bold, plain, unlinked].map(|body| {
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
            // Pairs with the first two lines deleted one at a time.
            let near = |action: &Move| !matches!(action, Move::Drop(from, to, _) if from != to || *from == 2);
            if near(&one) {
                let pairs = structure().into_iter().filter(near);
                second.extend(pairs.map(|two| (vec![one, two], false)));
            }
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
            for (key, (n, length, example)) in found {
                let seen = faults.entry(key).or_insert((0, length, example));
                seen.0 += n;
            }
        }
    });
    let failed: usize = faults.values().map(|(n, ..)| n).sum();
    println!("{count} turn histories, {failed} with a fault");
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
    let updated = Peer::new(104, &state, &source);
    assert_eq!(Numbers::new(&source).update(&updated.doc, Second), None);
    assert_eq!(shown(&updated.doc), VALUES.map(|own| own[2]));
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

/// One person does everything, one step at a time: every undo and redo shows what that step showed.
fn one_person(length: u32) {
    let bytes = Package::new(&lines()).bytes();
    let tail = [Move::Undo, Move::Redo, Second, Alone];
    let source = seed(&bytes);
    let mut numbers = Numbers::new(&source);
    let (mut count, mut failed) = (0, 0);
    for state in states(&bytes) {
        for begin in [
            &[][..],
            &[First],
            &[First, Move::Undo],
            &[First, Second, Move::Undo],
        ] {
            for one in structure() {
                for word in 0..tail.len().pow(length) {
                    count += 1;
                    let mut person = Peer::new(101, &state, &source);
                    let word = (0..length).map(|i| tail[word / tail.len().pow(i) % tail.len()]);
                    let moves: Vec<_> = begin.iter().copied().chain([one]).chain(word).collect();
                    let mut steps = vec![Some(view(&person.doc))];
                    for (i, &action) in moves.iter().enumerate() {
                        let before = view(&person.doc);
                        let depth = person.undo.undo_depth();
                        person.undo.add_undo_barrier();
                        let found = act(&mut person, action, &mut numbers);
                        let now = view(&person.doc);
                        let reached = person.undo.undo_depth();
                        let expected = if matches!(action, Move::Undo | Move::Redo) {
                            steps[reached].clone()
                        } else if reached == depth {
                            Some(before.clone())
                        } else {
                            steps.truncate(depth + 1);
                            steps.resize(reached, None);
                            steps.push(Some(now.clone()));
                            None
                        };
                        let moved =
                            matches!(action, First | Second | Alone) && now.text != before.text;
                        if let Some(kind) = found
                            .or_else(|| fault(&now, one == CutNumber))
                            .or(moved.then_some("text"))
                            .or(expected.is_some_and(|step| step != now).then_some("step"))
                        {
                            failed += 1;
                            println!("FAULT {kind} one person {moves:?} at {i}: {now:?}");
                            break;
                        }
                    }
                }
            }
        }
    }
    println!("{count} histories of one person, {failed} with a fault");
    assert_eq!(failed, 0);
}

#[test]
fn one_person_edits_updates_and_undoes() {
    one_person(3);
}

#[test]
#[ignore = "longer histories of one person"]
fn one_person_long() {
    one_person(5);
}
