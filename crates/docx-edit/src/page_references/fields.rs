use std::cell::Cell;
use std::collections::HashMap;
use std::ops::Range;

use serde_json::Value;
use yrs::types::text::{Diff, YChange};
use yrs::{Any, Map, MapRef, Out, ReadTxn, SharedRef, Text, Transact};

use super::{EditingDoc, Line, Number, References, Scan, Target, reference};
use crate::{KIND_KEY, PARA_ID, is_pilcrow, map_string, out_len, story_text};

/// A paragraph of a story: its id, how many units it holds, its mark and its runs.
type Runs<'a> = (String, u32, &'a MapRef, &'a [Diff<YChange>]);

/// One line: its paragraph, what it shows, how many page references it holds and those that can be updated.
struct Shown {
    id: String,
    text: String,
    references: usize,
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
    let mut numbers = Vec::new();
    let mut read = Vec::new();
    for Group { source, lines } in groups {
        let held: usize = lines.iter().map(|line| line.references).sum();
        let had = source.map_or(0, |ordinal| scan.references(ordinal));
        // More page references than the file has here came out of the contents.
        let moved = held > had;
        if !moved && !source.is_some_and(|ordinal| scan.updates(ordinal)) {
            continue;
        }
        // They may have come out of a locked one.
        let unsure = moved && !scan.locked.is_empty();
        for line in lines {
            let mut stays = held < had && !line.text.is_empty()
                || line.numbers.len() < line.references
                || unsure && line.references > 0;
            for (number, name) in line.numbers.into_iter().filter(|_| !unsure) {
                let target = targets.get(&name).cloned().flatten();
                match target.filter(|_| !scan.refused.contains(&name)) {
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

fn shown(id: &str, runs: &[Diff<YChange>], txn: &impl ReadTxn) -> Shown {
    let mut line = Shown {
        id: id.to_owned(),
        text: String::new(),
        references: 0,
        numbers: Vec::new(),
    };
    for diff in runs {
        match &diff.insert {
            Out::Any(Any::String(text)) => line.text.push_str(text),
            Out::YMap(map) => {
                let display = map_string(map, txn, "displayText").unwrap_or_default();
                if let Some(number) = embedded(map, txn, &display) {
                    let suggested = diff.attributes.as_ref().is_some_and(|attrs| {
                        attrs.contains_key(crate::INS) || attrs.contains_key(crate::DEL)
                    });
                    line.references += 1;
                    line.numbers.extend(number.filter(|_| !suggested));
                }
                line.text.push_str(&display);
            }
            _ => {}
        }
    }
    line
}

fn bookmarks(map: &MapRef, txn: &impl ReadTxn, mut record: impl FnMut(&str, u32)) {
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
    let text = |runs: &[Value]| -> String {
        runs.iter()
            .flat_map(|run| run["content"].as_array().into_iter().flatten())
            .filter_map(|item| item["text"].as_str())
            .collect()
    };
    let shown = text(field.pointer("/structuredResult/inline")?.as_array()?);
    // A hidden number is not in the text, where only the title may hold its digits.
    let others = text(&inline[..index]) + &text(&inline[index + 1..]);
    if shown.is_empty() || display == others {
        return None;
    }
    let at = display.find(&shown)?;
    let at = if display.rfind(&shown)? == at {
        at
    } else {
        let suffix = text(&inline[index + 1..]);
        display.strip_suffix(&suffix)?.strip_suffix(&shown)?.len()
    };
    Some((&mut inline[index], at..at + shown.len()))
}

/// The page reference a field shows, if it shows one that is not locked: the number with the
/// bookmark it names, or `None` inside for one that cannot be updated.
fn embedded(map: &MapRef, txn: &impl ReadTxn, display: &str) -> Option<Option<(Number, String)>> {
    let kind = map_string(map, txn, "fieldType")?;
    if display.is_empty() || !matches!(kind.as_str(), "PAGEREF" | "TOC") {
        return None;
    }
    let mut data: Value = serde_json::from_str(&map_string(map, txn, "fieldData")?).ok()?;
    if data["fldLock"] == true {
        return None;
    }
    let (instruction, label) = if kind == "PAGEREF" {
        (map_string(map, txn, "instruction"), 0..display.len())
    } else {
        let inline = data.pointer("/structuredResult/inline")?.as_array()?;
        inline
            .iter()
            .find(|child| is_shown_by_owner(child) && child["fldLock"] != true)?;
        let Some((field, label)) = pageref(&mut data, display) else {
            return Some(None);
        };
        (field["instruction"].as_str().map(str::to_owned), label)
    };
    let number = instruction
        .and_then(|instruction| reference(&instruction))
        .map(|bookmark| {
            let number = Number {
                field: map.hook(),
                prefix: display[..label.start].to_owned(),
                suffix: display[label.end..].to_owned(),
                shown: display[label].to_owned(),
            };
            (number, bookmark)
        });
    Some(number)
}

fn replace_runs(runs: &mut Value, value: &str) {
    let mut next = value;
    for run in runs.as_array_mut().into_iter().flatten() {
        if run["type"] != "run" {
            continue;
        }
        for item in run["content"].as_array_mut().into_iter().flatten() {
            if item["type"] == "text" {
                item["text"] = Value::String(next.to_owned());
                next = "";
            }
        }
    }
}

fn set_result(field: &mut Value, value: &str) {
    for path in [
        "/content",
        "/fieldResult",
        "/structuredResult/inline",
        "/fieldTree/result/inline",
    ] {
        if let Some(runs) = field.pointer_mut(path) {
            replace_runs(runs, value);
        }
    }
    if let Some(object) = field.as_object_mut() {
        object.remove("sourceRunXml");
        object.remove("sourceRunDigest");
    }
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
        _ => return None,
    }
    Some(data)
}
