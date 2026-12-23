//! Two people take turns on the same contents lines and read each other in between or not:
//! every line keeps exactly one of its own numbers.

use super::*;
use crate::MergeDirection;
use crate::page_references::Contents;

/// Source, first and second value. No two lines share a digit, so each digit tells its line.
const VALUES: [[&str; 3]; 3] = [["1", "22", "333"], ["4", "55", "666"], ["7", "7", "7"]];
const TITLES: [&str; 3] = ["Intro", "Ideas", "Items"];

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

    /// Whether the update settled.
    fn update(&mut self, doc: &EditingDoc, action: Move) -> bool {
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
        let Some(changes) = changes else { return false };
        doc.write_page_numbers(&changes).unwrap() == changes.len()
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

/// False if an update was refused.
fn act(peer: &mut Peer, action: Move, numbers: &mut Numbers) -> bool {
    let ctx = EditCtx::local("", "");
    let doc = &peer.doc;
    match action {
        First | Second | Alone => {
            return numbers.update(doc, action);
        }
        Move::Undo => {
            peer.undo.undo();
            return true;
        }
        Move::Redo => {
            peer.undo.redo();
            return true;
        }
        _ => {}
    }
    let view = view(doc);
    if let Move::Drop(from, to, how) = action {
        let (Some(first), Some(last)) = (view.find(TITLES[from]), view.find(TITLES[to])) else {
            return true;
        };
        let start = view[..first].rfind('\n').unwrap() + 1;
        let end = last + view[last..].find('\n').unwrap();
        let cut = match how {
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
        return true;
    }
    let own = |c: char| VALUES[0].concat().contains(c);
    let (Some(start), Some(end)) = (view.find(own), view.rfind(own)) else {
        return true;
    };
    let tab = view[..start].rfind('\t');
    let at = |spot| {
        Some(match spot {
            Spot::Line => view.find(TITLES[0])?,
            Spot::Title => view.find(TITLES[0])? + 2,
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
    true
}

/// Every line that is left shows one number, and one of its own.
fn fault(view: &str) -> Option<&'static str> {
    let text = view.replace(['\t', '\n', '_', 'x', 'T'], "");
    let mut entries = text.split('I');
    if entries.next() != Some("") {
        return Some("title");
    }
    entries.find_map(|entry| {
        let number = entry.trim_start_matches(|c: char| c.is_ascii_lowercase());
        let title = &entry[..entry.len() - number.len()];
        let Some(line) = TITLES.iter().position(|own| own[1..] == *title) else {
            return Some("title");
        };
        if number.is_empty() {
            Some("lost")
        } else if VALUES[line].contains(&number) {
            None
        } else if number.contains(|c| VALUES[line].concat().contains(c)) {
            Some("doubled")
        } else {
            Some("wrong")
        }
    })
}

/// The view without the numbers whose own line somebody deleted.
fn of_shown_lines(view: &str) -> String {
    let deleted = |c| {
        let line = VALUES.iter().position(|own| own.concat().contains(c));
        line.is_some_and(|line| !view.contains(TITLES[line]))
    };
    view.replace(deleted, "")
}

/// All text that is not a number.
fn outside(peer: &Peer) -> String {
    view(&peer.doc).replace(|c: char| c.is_ascii_digit(), "")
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
    let unread = !reads[1] || !reads[0] && !turns[0].is_empty();
    let ids = if swap { [102, 101] } else { [101, 102] };
    let mut people = ids.map(|id| person(id, state, source));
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
            if !act(&mut people[who], action, numbers) {
                return Some(("refused", i, view(&people[who].doc)));
            }
            let of_numbers = who == 0 || matches!(action, First | Second | Alone);
            if of_numbers && outside(&people[who]) != text {
                return Some(("text", i, view(&people[who].doc)));
            }
        }
        let now = view(&people[who].doc);
        if let Some(kind) = fault(&now) {
            let kind = healed(kind, &now, unread, &mut people, numbers);
            return Some((kind, i, now));
        }
    }
    let text = outside(&people[1]);
    agree(&people);
    if outside(&people[0]) != text {
        return Some(("text", 4, view(&people[0].doc)));
    }
    let now = view(&people[0].doc);
    let kind = healed(fault(&now)?, &now, unread, &mut people, numbers);
    Some((kind, 4, now))
}

/// What is left of a fault after one more update.
fn healed(
    kind: &'static str,
    now: &str,
    unread: bool,
    people: &mut [Peer; 2],
    numbers: &mut Numbers,
) -> &'static str {
    // A number written while somebody else deletes its line stays without a line.
    if unread && fault(&of_shown_lines(now)).is_none() {
        return "alone";
    }
    agree(people);
    numbers.update(&people[0].doc, Second);
    agree(people);
    let still = fault(&of_shown_lines(&view(&people[0].doc)));
    match (kind, still) {
        ("title", None) => "title, heals",
        ("lost", None) => "lost, heals",
        ("doubled", None) => "doubled, heals",
        ("wrong", None) => "wrong, heals",
        _ => kind,
    }
}

fn structure() -> Vec<Move> {
    let lines = [Spot::Line, Spot::Title, Spot::Tab].map(Enter);
    let around = [Spot::Number, Spot::Inside, Spot::After];
    let typed = ["\t", "x"].map(|text| around.map(|spot| Type(text, spot)));
    [&lines[..], &around.map(Enter), typed.as_flattened()]
        .concat()
        .into_iter()
        .chain([Join, JoinBack, CutTab])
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
    let body = contents(&["1", "4", "7"], "", 3);
    let body = TITLES.iter().fold(body, |body, title| {
        body.replacen("<w:t>Intro</w:t>", &format!("<w:t>{title} </w:t>"), 1)
    });
    body.replace(" </w:t>", "</w:t>")
}

fn run(all: bool) {
    let bold = lines();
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
    let (alone, failed) = faults
        .iter()
        .fold((0, 0), |(alone, failed), ((kind, _), (n, ..))| {
            if *kind == "alone" {
                (alone + n, failed)
            } else {
                (alone, failed + n)
            }
        });
    println!("{count} turn histories, {failed} with a wrong text, {alone} numbers without a line");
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
    assert!(view(&updated.doc).contains("Intro\t333\nIdeas\t666\nItems\t7\n"));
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

/// One person does everything: deletes, joins and types, updates, undoes and redoes.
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
                    let mut person = person(101, &state, &source);
                    let word = (0..length).map(|i| tail[word / tail.len().pow(i) % tail.len()]);
                    let moves: Vec<_> = begin.iter().copied().chain([one]).chain(word).collect();
                    for (i, &action) in moves.iter().enumerate() {
                        let text = outside(&person);
                        let settled = act(&mut person, action, &mut numbers);
                        let now = view(&person.doc);
                        let same =
                            !matches!(action, First | Second | Alone) || outside(&person) == text;
                        if let Some(kind) = fault(&now)
                            .or((!same).then_some("text"))
                            .or((!settled).then_some("refused"))
                        {
                            failed += 1;
                            println!("FAULT {kind} one person {:?} at {i}: {now:?}", moves);
                            break;
                        }
                    }
                }
            }
        }
    }
    println!("{count} histories of one person, {failed} with a wrong text");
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
