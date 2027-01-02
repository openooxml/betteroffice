use std::cell::Cell;
use std::collections::{BTreeSet, HashMap, HashSet};
use std::ops::Range;

use serde_json::{Value, json};
use yrs::types::text::{Diff, YChange};
use yrs::{Any, Map, MapRef, Out, ReadTxn, SharedRef, Text, Transact};

use super::{EditingDoc, Line, Number, References, Scan, Target, bookmark, reference};
use crate::seed::unlinked_toc_entry_runs;
use crate::{KIND_KEY, PARA_ID, is_pilcrow, map_string, out_len, story_text};

/// A paragraph of a story: its id, how many units it holds, its mark and its runs.
type Runs<'a> = (String, u32, &'a MapRef, &'a [Diff<YChange>]);

/// One line: its paragraph, what it shows, the bookmarks of its page references and those
/// references that can be updated.
struct Shown {
    id: String,
    text: String,
    references: Vec<String>,
    numbers: Vec<(Number, String)>,
}

/// A paragraph of the file with the paragraphs that were added behind it.
struct Group {
    source: Option<u32>,
    lines: Vec<Shown>,
}

pub(super) fn read(
    doc: &EditingDoc,
    scan: &Scan,
    paragraphs: &HashMap<String, HashMap<String, u32>>,
) -> References {
    let mut targets = HashMap::<String, Option<Target>>::new();
    let mut latest = HashMap::new();
    let mut groups: Vec<Group> = Vec::new();
    let txn = doc.doc.transact();
    for (story, ids) in paragraphs {
        let Some(text) = story_text(&txn, story) else {
            continue;
        };
        let diffs = text.diff(&txn, YChange::identity);
        let mut lines: Vec<Runs<'_>> = Vec::new();
        let (mut first, mut start, mut at) = (0, 0, 0);
        for (i, diff) in diffs.iter().enumerate() {
            let end = at;
            at += out_len(&diff.insert);
            let Out::YMap(map) = &diff.insert else {
                continue;
            };
            if is_pilcrow(map, &txn) {
                if let Some(id) = map_string(map, &txn, PARA_ID) {
                    lines.push((id, end - start, map, &diffs[first..i]));
                }
            } else if end != start
                || !map_string(map, &txn, KIND_KEY)
                    .is_some_and(|kind| crate::segments::is_block_embed(&kind))
            {
                continue;
            }
            start = at;
            first = i + 1;
        }
        let begin = groups.len();
        for (i, (id, len, map, runs)) in lines.iter().enumerate() {
            let source = ids.get(id);
            let mut record = |name: &str, paragraph: &str, offset| {
                if scan.repeated.contains(name) {
                    let Some(&ordinal) = source else { return };
                    let last = latest.entry(name.to_owned()).or_insert(ordinal);
                    if ordinal < *last {
                        return;
                    }
                    if ordinal > *last {
                        targets.remove(name);
                        *last = ordinal;
                    }
                }
                targets
                    .entry(name.to_owned())
                    .and_modify(|stored| match stored {
                        Some(target) if target.paragraph == paragraph => {
                            target.offset = target.offset.max(offset);
                        }
                        _ => *stored = None,
                    })
                    .or_insert_with(|| {
                        Some(Target {
                            paragraph: paragraph.to_owned(),
                            offset,
                        })
                    });
            };
            bookmarks(map, &txn, |name, offset| record(name, id, offset));
            if let Some(links) = source.and_then(|ordinal| scan.links.get(ordinal)) {
                for (name, offset) in links {
                    let (mut target, mut width, mut at) = (id, *len, *offset);
                    for (next, len, _, _) in &lines[i + 1..] {
                        if at < width || ids.contains_key(next) {
                            break;
                        }
                        at -= width;
                        target = next;
                        width = *len;
                    }
                    record(name, target, at.min(width));
                }
            }
            if source.is_some() || groups.len() == begin {
                groups.push(Group {
                    source: source.copied(),
                    lines: Vec::new(),
                });
            }
            groups.last_mut().unwrap().lines.push(shown(id, runs, &txn));
        }
    }
    let joined = joined(scan, paragraphs);
    let mut numbers = Vec::new();
    let mut read = Vec::new();
    for Group { source, lines } in groups {
        let had = source.map_or(&[][..], |ordinal| scan.references(ordinal));
        let held = || lines.iter().flat_map(|line| &line.references);
        // More page references than the file has here came out of the contents.
        let moved = held().count() > had.len();
        if !moved && !source.is_some_and(|ordinal| scan.updates(ordinal)) {
            continue;
        }
        let gone = held().count() < had.len();
        // They, or one to another bookmark, may have come out of a locked one.
        let others = moved || held().any(|name| !had.contains(name));
        let unsure = others && !scan.locked.is_empty();
        for line in lines {
            let mut stays = gone && !line.text.is_empty()
                || line.numbers.len() < line.references.len()
                || unsure && !line.references.is_empty();
            for (number, name) in line.numbers.into_iter().filter(|_| !unsure) {
                let target = targets.get(&name).cloned().flatten();
                let known = !scan.refused.contains(&name)
                    && !source.is_some_and(|line| joined.contains(&(line, &name)));
                match target.filter(|_| known) {
                    Some(target) => numbers.push((number, target, read.len())),
                    None => stays = true,
                }
            }
            read.push(Line {
                id: line.id,
                text: line.text,
                stays: Cell::new(stays),
            });
        }
    }
    References {
        numbers,
        lines: read,
    }
}

/// The page references of locked lines that are gone, each with the lines left next to it: one of
/// them holds it when they were joined.
fn joined<'a>(
    scan: &'a Scan,
    paragraphs: &HashMap<String, HashMap<String, u32>>,
) -> HashSet<(u32, &'a str)> {
    let mut joined = HashSet::new();
    let held: HashSet<u32> = paragraphs
        .values()
        .flat_map(HashMap::values)
        .copied()
        .collect();
    let gone: Vec<u32> = scan.locked.difference(&held).copied().collect();
    for ids in paragraphs.values().filter(|_| !gone.is_empty()) {
        let held: BTreeSet<u32> = ids.values().copied().collect();
        for &gone in &gone {
            let next = [held.range(..gone).next_back(), held.range(gone..).next()];
            for &line in next.into_iter().flatten() {
                let names = scan.references(gone).iter();
                joined.extend(names.map(|name| (line, name.as_str())));
            }
        }
    }
    joined
}

fn shown(id: &str, runs: &[Diff<YChange>], txn: &impl ReadTxn) -> Shown {
    let mut line = Shown {
        id: id.to_owned(),
        text: String::new(),
        references: Vec::new(),
        numbers: Vec::new(),
    };
    for diff in runs {
        match &diff.insert {
            Out::Any(Any::String(text)) => line.text.push_str(text),
            Out::YMap(map) => {
                let display = map_string(map, txn, "displayText").unwrap_or_default();
                if let Some((name, number)) = embedded(map, txn, &display) {
                    let suggested = diff.attributes.as_ref().is_some_and(|attrs| {
                        attrs.contains_key(crate::INS) || attrs.contains_key(crate::DEL)
                    });
                    line.references.push(name);
                    line.numbers.extend(number.filter(|_| !suggested));
                }
                line.text.push_str(&display);
            }
            _ => {}
        }
    }
    line
}

pub(super) fn bookmarks(map: &MapRef, txn: &impl ReadTxn, mut record: impl FnMut(&str, u32)) {
    let Some(Out::Any(Any::Array(entries))) = map.get(txn, "bookmarks") else {
        return;
    };
    for entry in entries.iter() {
        let Any::Map(entry) = entry else { continue };
        let offset = entry
            .get("offset")
            .and_then(|n| u32::try_from(n.clone()).ok())
            .unwrap_or_default();
        let Some(Any::String(name)) = entry.get("name") else {
            continue;
        };
        match entry.get("kind") {
            Some(Any::String(kind)) if kind.as_ref() == "start" => record(name, offset),
            None => record(name, 0),
            _ => {}
        }
    }
}

/// Whether a page reference in a contents field is part of the text the contents field shows: a
/// simple field is a unit of its own.
fn is_shown_by_owner(child: &Value) -> bool {
    child["type"] == "complexField" && child["fieldType"] == "PAGEREF"
}

pub(super) fn pageref<'a>(
    data: &'a mut Value,
    display: &str,
) -> Option<(&'a mut Value, Range<usize>)> {
    // This title is text of the story and not part of what the field shows.
    let title = unlinked_toc_entry_runs(data).map_or(0, <[Value]>::len);
    let inline = data
        .pointer_mut("/structuredResult/inline")?
        .as_array_mut()?;
    let mut indices = inline
        .iter()
        .enumerate()
        .filter(|(_, child)| is_shown_by_owner(child));
    let (index, field) = indices.next()?;
    if indices.next().is_some() {
        return None;
    }
    let [before, after] = [inline.get(title..index)?, &inline[index + 1..]].map(text);
    let shown = text(field.pointer("/structuredResult/inline")?.as_array()?);
    // A title in the field may hold the same digits, so all of its text has to fit.
    if display != format!("{before}{shown}{after}") || !shows(field, &shown) {
        return None;
    }
    Some((&mut inline[index], before.len()..before.len() + shown.len()))
}

/// The text of the runs among `children`, that of a field in them left out.
fn text(children: &[Value]) -> String {
    let runs = children.iter().filter(|child| child["type"] == "run");
    runs.flat_map(|run| run["content"].as_array().into_iter().flatten())
        .filter(|item| item["type"] == "text")
        .filter_map(|item| item["text"].as_str())
        .collect()
}

/// Where the data of a field keeps the runs of its result.
const RESULTS: [&str; 4] = [
    "content",
    "fieldResult",
    "structuredResult/inline",
    "fieldTree/result/inline",
];

/// Whether the result of a page reference is `number` in runs that are all hidden or all shown,
/// so that an update can write all of a new one into the first of them.
fn shows(field: &Value, number: &str) -> bool {
    let results: Vec<_> = RESULTS
        .iter()
        .filter_map(|path| field.pointer(&format!("/{path}"))?.as_array())
        .collect();
    let look = |run: &Value| ["hidden", "styleId"].map(|key| run["formatting"][key].clone());
    !results.is_empty()
        && results.iter().all(|runs| {
            let mut shown = runs
                .iter()
                .filter(|run| !text(std::slice::from_ref(run)).is_empty())
                .map(look);
            let first = shown.next();
            text(runs) == number && first.is_some() && shown.all(|look| Some(look) == first)
        })
}

/// The page reference a field shows, if it shows one that is not locked: the bookmark it names,
/// and the number with that bookmark if it can be updated.
fn embedded(
    map: &MapRef,
    txn: &impl ReadTxn,
    display: &str,
) -> Option<(String, Option<(Number, String)>)> {
    let kind = map_string(map, txn, "fieldType")?;
    if display.is_empty() || !matches!(kind.as_str(), "PAGEREF" | "TOC") {
        return None;
    }
    let mut data: Value = serde_json::from_str(&map_string(map, txn, "fieldData")?).ok()?;
    if data["fldLock"] == true {
        return None;
    }
    let (instruction, label) = if kind == "PAGEREF" {
        let instruction = map_string(map, txn, "instruction").unwrap_or_default();
        let label = shows(&data, display).then_some(0..display.len());
        (instruction, label)
    } else {
        let inline = data.pointer("/structuredResult/inline")?.as_array()?;
        let field = inline
            .iter()
            .find(|child| is_shown_by_owner(child) && child["fldLock"] != true)?;
        let instruction = field["instruction"].as_str().unwrap_or_default().to_owned();
        (
            instruction,
            pageref(&mut data, display).map(|(_, label)| label),
        )
    };
    let number = label.zip(reference(&instruction)).map(|(label, bookmark)| {
        let number = Number {
            field: map.hook(),
            prefix: display[..label.start].to_owned(),
            suffix: display[label.end..].to_owned(),
            shown: display[label].to_owned(),
        };
        (number, bookmark)
    });
    Some((bookmark(&instruction), number))
}

/// Writes `value` into the first text of `runs` that shows something and empties the others.
fn replace_runs(runs: &mut Value, value: &str) {
    let runs = runs.as_array_mut().into_iter().flatten();
    let runs = runs.filter(|run| run["type"] == "run");
    let items = runs.flat_map(|run| run["content"].as_array_mut().into_iter().flatten());
    let mut next = value;
    for item in items.filter(|item| item["type"] == "text" && item["text"] != "") {
        item["text"] = Value::String(std::mem::take(&mut next).to_owned());
    }
}

fn set_result(field: &mut Value, value: &str) {
    for path in RESULTS {
        if let Some(runs) = field.pointer_mut(&format!("/{path}")) {
            replace_runs(runs, value);
        }
    }
    if let Some(object) = field.as_object_mut() {
        object.remove("sourceRunXml");
        object.remove("sourceRunDigest");
    }
}

/// The data of a field with another `instruction` and `value` as its only result, formatted as
/// before.
pub(crate) fn rewritten(original: &str, instruction: &str, value: &str) -> Option<String> {
    let mut data: Value = serde_json::from_str(original).ok()?;
    let simple = data["type"] == "simpleField";
    let results = RESULTS.iter();
    let mut runs = results.filter_map(|path| data.pointer(&format!("/{path}"))?.as_array());
    let run = runs.find_map(|runs| runs.iter().find(|run| run["type"] == "run"));
    let mut run = match run {
        Some(run) => run.clone(),
        None => json!({ "type": "run", "formatting": data["formatting"] }),
    };
    run["content"] = json!([{ "type": "text", "text": value }]);
    let object = data.as_object_mut()?;
    for key in [
        "dirty",
        "sourceRunXml",
        "sourceRunDigest",
        "structuredCode",
        "structuredResult",
        "fieldTree",
    ] {
        object.remove(key);
    }
    object.insert("instruction".to_owned(), json!(instruction));
    if simple {
        object.insert("content".to_owned(), json!([run]));
    } else {
        object.insert("fieldCode".to_owned(), json!([]));
        object.insert("fieldResult".to_owned(), json!([run]));
    }
    serde_json::to_string(&data).ok()
}

pub(crate) fn field_update(
    map: &MapRef,
    txn: &impl ReadTxn,
    value: &str,
) -> Option<([String; 2], [String; 2])> {
    let display = map_string(map, txn, "displayText")?;
    if display == value {
        return None;
    }
    if map_string(map, txn, KIND_KEY)?.as_str() != "field" {
        return None;
    }
    let original = map_string(map, txn, "fieldData")?;
    let data = updated(&original, &display, value)?;
    Some((
        [display, original],
        [value.to_owned(), serde_json::to_string(&data).ok()?],
    ))
}

/// The data of a field that shows `display` once an update makes it show `value`.
pub(super) fn updated(original: &str, display: &str, value: &str) -> Option<Value> {
    let mut data: Value = serde_json::from_str(original).ok()?;
    match data["fieldType"].as_str()? {
        "PAGEREF" => set_result(&mut data, value),
        "TOC" => {
            let (field, span) = pageref(&mut data, display)?;
            let label = value
                .strip_prefix(&display[..span.start])?
                .strip_suffix(&display[span.end..])?;
            set_result(field, label);
        }
        _ if data["instruction"]
            .as_str()
            .is_some_and(docx_parse::is_formula)
            && shows(&data, display) =>
        {
            set_result(&mut data, value);
        }
        _ => return None,
    }
    Some(data)
}
