use std::collections::HashMap;
use std::ops::Range;

use serde_json::Value;
use yrs::types::text::{Diff, YChange};
use yrs::{Any, Map, MapRef, Out, ReadTxn, Text, TextRef, Transact};

use super::{
    EditingDoc, Entry, Number, References, Scan, StoryRange, Target, reference, utf16_len,
};
use crate::{KIND_KEY, PARA_ID, is_pilcrow, map_string, out_len, story_text};

type Line<'a> = (String, u32, u32, &'a MapRef, &'a [Diff<YChange>]);

pub(super) fn read(
    doc: &EditingDoc,
    scan: &Scan,
    paragraphs: &HashMap<String, HashMap<String, u32>>,
) -> References {
    let mut targets = HashMap::<String, Option<Target>>::new();
    let mut latest = HashMap::new();
    let mut pending = Vec::new();
    let mut skipped = Vec::new();
    let txn = doc.doc.transact();
    for (story, ids) in paragraphs {
        let Some(text) = story_text(&txn, story) else {
            continue;
        };
        let diffs = text.diff(&txn, YChange::identity);
        let mut lines: Vec<Line<'_>> = Vec::new();
        let (mut first, mut start, mut at) = (0, 0, 0);
        for (i, diff) in diffs.iter().enumerate() {
            let end = at;
            at += out_len(&diff.insert);
            let Out::YMap(map) = &diff.insert else {
                continue;
            };
            if is_pilcrow(map, &txn) {
                if let Some(id) = map_string(map, &txn, PARA_ID) {
                    lines.push((id, start, end - start, map, &diffs[first..i]));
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
        for (i, (id, base, len, map, runs)) in lines.iter().enumerate() {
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
            let last_bookmark = bookmarks(map, &txn, |name, offset| record(name, id, offset));
            let Some(ordinal) = source else { continue };
            if let Some(links) = scan.links.get(ordinal) {
                for (name, offset) in links {
                    let (mut target, mut width, mut at) = (id, *len, *offset);
                    for (next, _, len, _, _) in &lines[i + 1..] {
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
            let Some(entry) = scan.entries.get(ordinal).filter(|_| *len > 0) else {
                continue;
            };
            let number = locate(story, &text, id, *base, runs, &txn, entry).filter(|number| {
                number.field
                    || last_bookmark <= number.range.start - *base && !broken(&lines[i + 1..], ids)
            });
            match number {
                Some(number) => pending.push((number, &entry.bookmark, shown(runs, &txn))),
                None => skipped.push(shown(runs, &txn)),
            }
        }
    }
    let mut numbers = Vec::new();
    for (number, name, line) in pending {
        let target = targets.get(name).cloned().flatten();
        match target.filter(|_| !scan.refused.contains(name)) {
            Some(target) => numbers.push((number, target)),
            None => skipped.push(line),
        }
    }
    References { numbers, skipped }
}

fn shown(runs: &[Diff<YChange>], txn: &impl ReadTxn) -> String {
    let text = |diff: &Diff<YChange>| match &diff.insert {
        Out::Any(Any::String(text)) => Some(text.to_string()),
        Out::YMap(map) => map_string(map, txn, "displayText"),
        _ => None,
    };
    runs.iter().filter_map(text).collect()
}

/// The bookmark that the link of a run names.
fn target(diff: &Diff<YChange>) -> Option<&str> {
    let Any::Map(link) = diff.attributes.as_ref()?.get(crate::format::HYPERLINK)? else {
        return None;
    };
    let Any::String(href) = link.get("href")? else {
        return None;
    };
    href.strip_prefix('#')
}

/// Text in new lines behind an entry may be the rest of its number.
fn broken(lines: &[Line<'_>], ids: &HashMap<String, u32>) -> bool {
    lines
        .iter()
        .take_while(|(id, ..)| !ids.contains_key(id))
        .any(|(_, _, len, ..)| *len > 0)
}

fn bookmarks(map: &MapRef, txn: &impl ReadTxn, mut record: impl FnMut(&str, u32)) -> u32 {
    let Some(Out::Any(Any::Array(entries))) = map.get(txn, "bookmarks") else {
        return 0;
    };
    let mut last = 0;
    for entry in entries.iter() {
        let Any::Map(entry) = entry else { continue };
        let offset = entry
            .get("offset")
            .and_then(|n| u32::try_from(n.clone()).ok())
            .unwrap_or_default();
        last = last.max(offset);
        let Some(Any::String(name)) = entry.get("name") else {
            continue;
        };
        match entry.get("kind") {
            Some(Any::String(kind)) if kind.as_ref() == "start" => record(name, offset),
            None => record(name, 0),
            _ => {}
        }
    }
    last
}

/// Deleting a line leaves its paragraph id, and so its entry, to the next one. The line itself has
/// to name the heading: a field by its own bookmark, text by the only link target of the line.
fn locate(
    story: &str,
    text: &TextRef,
    id: &str,
    start: u32,
    runs: &[Diff<YChange>],
    txn: &impl ReadTxn,
    entry: &Entry,
) -> Option<Number> {
    let mut field = None;
    let mut tabs = 0;
    let mut at = start;
    let mut span = start..start;
    let mut shown = String::new();
    let mut marked = true;
    let mut blocked = false;
    let mut proven = false;
    for diff in runs {
        let from = at;
        at += out_len(&diff.insert);
        let pending = diff
            .attributes
            .as_ref()
            .is_some_and(|a| a.contains_key(crate::INS) || a.contains_key(crate::DEL));
        if let Out::Any(Any::String(value)) = &diff.insert {
            if let Some(name) = target(diff) {
                proven = true;
                blocked |= name != entry.bookmark;
            }
            let mut parts = value.rsplit('\t');
            let tail = parts.next()?;
            tabs += parts.count();
            if entry.text_tabs != Some(tabs) || tail.is_empty() {
                continue;
            }
            let first = at - utf16_len(tail);
            if shown.is_empty() {
                span.start = first;
            } else if span.end != first {
                blocked = true;
            }
            span.end = at;
            shown.push_str(tail);
            blocked |= pending;
            marked = marked
                && crate::page_numbers::number(diff).is_some_and(|n| {
                    n.entry == id && (first..at).all(|i| n.contains(text, txn, i))
                });
            continue;
        }
        if let Out::YMap(map) = &diff.insert
            && map_string(map, txn, KIND_KEY).as_deref() == Some("field")
        {
            let display = map_string(map, txn, "displayText").unwrap_or_default();
            let range = StoryRange::new(story, from, at);
            if let Some(number) = embedded(map, txn, entry, range, &display) {
                if pending || field.is_some() {
                    return None;
                }
                field = Some(number);
            }
            if display.is_empty() && map.contains_key(txn, "resultProjection") {
                continue;
            }
        }
        blocked |= entry.text_tabs == Some(tabs);
    }
    if field.is_some() {
        return field;
    }
    if blocked
        || !proven
        || entry.text_tabs != Some(tabs)
        || shown.is_empty()
        || !(shown == entry.cached || marked || shown.bytes().all(|b| b.is_ascii_digit()))
    {
        return None;
    }
    Some(Number {
        range: StoryRange::new(story, span.start, span.end),
        field: false,
        prefix: String::new(),
        suffix: String::new(),
        shown,
    })
}

fn pageref<'a>(data: &'a mut Value, display: &str) -> Option<(&'a mut Value, Range<usize>)> {
    let inline = data
        .pointer_mut("/structuredResult/inline")?
        .as_array_mut()?;
    let mut indices = inline
        .iter()
        .enumerate()
        .filter(|(_, child)| child["fieldType"] == "PAGEREF");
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
    let result = field
        .pointer("/structuredResult/inline")
        .or_else(|| field.get("content"))?;
    let shown = text(result.as_array()?);
    if shown.is_empty() {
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

fn embedded(
    map: &MapRef,
    txn: &impl ReadTxn,
    entry: &Entry,
    range: StoryRange,
    display: &str,
) -> Option<Number> {
    let mut data: Value = serde_json::from_str(&map_string(map, txn, "fieldData")?).ok()?;
    let (instruction, label) = match data["fieldType"].as_str()? {
        "PAGEREF" => (map_string(map, txn, "instruction")?, 0..display.len()),
        "TOC" => {
            let (field, label) = pageref(&mut data, display)?;
            (field["instruction"].as_str()?.to_owned(), label)
        }
        _ => return None,
    };
    if reference(&instruction)? != entry.bookmark {
        return None;
    }
    Some(Number {
        range,
        field: true,
        prefix: display[..label.start].to_owned(),
        suffix: display[label.end..].to_owned(),
        shown: display[label].to_owned(),
    })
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
    let mut data: Value = serde_json::from_str(&original).ok()?;
    match data["fieldType"].as_str()? {
        "PAGEREF" => set_result(&mut data, value),
        "TOC" => {
            let (field, span) = pageref(&mut data, &display)?;
            let label = value
                .strip_prefix(&display[..span.start])?
                .strip_suffix(&display[span.end..])?;
            set_result(field, label);
        }
        _ => return None,
    }
    Some((
        [display, original],
        [value.to_owned(), serde_json::to_string(&data).ok()?],
    ))
}
