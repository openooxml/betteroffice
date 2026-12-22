use std::collections::{BTreeMap, HashMap};

use serde_json::Value;
use yrs::types::text::{Diff, YChange};
use yrs::{Any, Map, MapRef, Out, ReadTxn, Text, Transact};

use super::{
    EditingDoc, Entry, Number, References, Scan, StoryRange, Target, reference, utf16_len,
};
use crate::{KIND_KEY, PARA_ID, is_pilcrow, map_string, out_len, story_text};

pub(super) fn read(
    doc: &EditingDoc,
    scan: &Scan,
    paragraphs: &HashMap<String, HashMap<String, u32>>,
) -> References {
    let mut targets = HashMap::<String, Option<Target>>::new();
    let mut pending = BTreeMap::new();
    let txn = doc.doc.transact();
    for (story, ids) in paragraphs {
        let Some(text) = story_text(&txn, story) else {
            continue;
        };
        let diffs = text.diff(&txn, YChange::identity);
        let (mut first, mut start, mut at) = (0, 0, 0);
        for (i, diff) in diffs.iter().enumerate() {
            let end = at;
            at += out_len(&diff.insert);
            let Out::YMap(map) = &diff.insert else {
                continue;
            };
            if !is_pilcrow(map, &txn) {
                if end == start
                    && map_string(map, &txn, KIND_KEY)
                        .is_some_and(|kind| crate::segments::is_block_embed(&kind))
                {
                    start = at;
                    first = i + 1;
                }
                continue;
            }
            let runs = &diffs[first..i];
            let base = start;
            start = at;
            first = i + 1;
            let Some(id) = map_string(map, &txn, PARA_ID) else {
                continue;
            };
            let mut record = |name: &str, offset| {
                targets
                    .entry(name.to_owned())
                    .and_modify(|stored| *stored = None)
                    .or_insert_with(|| {
                        Some(Target {
                            paragraph: id.clone(),
                            offset,
                        })
                    });
            };
            bookmarks(map, &txn, &mut record);
            let Some(ordinal) = ids.get(&id) else {
                continue;
            };
            if let Some(links) = scan.links.get(ordinal) {
                for (name, offset) in links {
                    record(name, (*offset).min(end - base));
                }
            }
            if let Some(entries) = scan.entries.get(ordinal) {
                for entry in entries {
                    if let Some(number) = locate(story, &id, base, runs, &txn, entry) {
                        pending
                            .entry((story, number.range.start))
                            .and_modify(|stored| *stored = None)
                            .or_insert(Some((number, &entry.bookmark)));
                    }
                }
            }
        }
    }
    let numbers = pending
        .into_values()
        .flatten()
        .filter(|(_, name)| !scan.refused.contains(*name))
        .filter_map(|(number, name)| Some((number, targets.get(name)?.clone()?)))
        .collect();
    References(numbers)
}

fn bookmarks(map: &MapRef, txn: &impl ReadTxn, record: &mut impl FnMut(&str, u32)) {
    let Some(Out::Any(Any::Array(entries))) = map.get(txn, "bookmarks") else {
        return;
    };
    for entry in entries.iter() {
        let Any::Map(entry) = entry else { continue };
        let Some(Any::String(name)) = entry.get("name") else {
            continue;
        };
        match entry.get("kind") {
            Some(Any::String(kind)) if kind.as_ref() == "start" => {
                let offset = entry
                    .get("offset")
                    .and_then(|n| u32::try_from(n.clone()).ok());
                record(name, offset.unwrap_or_default());
            }
            None => record(name, 0),
            _ => {}
        }
    }
}

fn locate(
    story: &str,
    id: &str,
    start: u32,
    runs: &[Diff<YChange>],
    txn: &impl ReadTxn,
    entry: &Entry,
) -> Option<Number> {
    let plain = |at, shown: String| Number {
        range: StoryRange::new(story, at, at + utf16_len(&shown)),
        field: false,
        prefix: String::new(),
        suffix: String::new(),
        shown,
    };
    let marked =
        |diff: &Diff<YChange>| crate::page_numbers::number(diff).is_some_and(|(key, _)| key == id);
    if let Some(first) = runs.iter().position(marked) {
        let last = runs.iter().rposition(marked)?;
        let at = start
            + runs[..first]
                .iter()
                .map(|d| out_len(&d.insert))
                .sum::<u32>();
        let mut shown = String::new();
        for diff in &runs[first..=last] {
            let Out::Any(Any::String(text)) = &diff.insert else {
                return None;
            };
            shown.push_str(text);
        }
        return Some(plain(at, shown));
    }

    let mut text = Vec::new();
    let mut offsets = Vec::new();
    let mut at = start;
    for diff in runs {
        match &diff.insert {
            Out::Any(Any::String(value)) => {
                for (i, unit) in value.encode_utf16().enumerate() {
                    if unit != u16::from(b'\t') {
                        text.push(unit);
                        offsets.push(Some(at + i as u32));
                    }
                }
            }
            Out::YMap(map) if map_string(map, txn, KIND_KEY).as_deref() == Some("field") => {
                let range = StoryRange::new(story, at, at + 1);
                let display = map_string(map, txn, "displayText").unwrap_or_default();
                if let Some(number) = embedded(map, txn, entry, range, &display) {
                    return Some(number);
                }
                text.extend(display.encode_utf16());
                offsets.resize(text.len(), None);
            }
            _ => {}
        }
        at += out_len(&diff.insert);
    }
    let len = utf16_len(&entry.cached) as usize;
    let find = |i: usize| {
        let at = offsets.get(i).copied().flatten()?;
        let end = i + len;
        let units = text.get(i..end)?.iter().copied();
        let positions = offsets[i..end].iter().copied();
        (units.eq(entry.cached.encode_utf16()) && positions.eq((at..at + len as u32).map(Some)))
            .then_some(at)
    };
    let left = find(entry.start.text as usize);
    let right = text
        .len()
        .checked_sub(entry.after as usize + len)
        .and_then(find);
    if left.is_some() && right.is_some() && left != right {
        return None;
    }
    Some(plain(left.or(right)?, entry.cached.clone()))
}

fn pageref<'a>(
    data: &'a mut Value,
    display: &str,
) -> Option<(&'a mut Value, std::ops::Range<usize>)> {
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

pub(crate) fn field_update(map: &MapRef, txn: &impl ReadTxn, value: &str) -> Option<String> {
    let display = map_string(map, txn, "displayText")?;
    if display == value {
        return None;
    }
    if map_string(map, txn, KIND_KEY)?.as_str() != "field" {
        return None;
    }
    let mut data: Value = serde_json::from_str(&map_string(map, txn, "fieldData")?).ok()?;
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
    serde_json::to_string(&data).ok()
}
