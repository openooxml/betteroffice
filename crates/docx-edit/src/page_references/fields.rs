use std::collections::HashMap;
use std::ops::Range;

use serde_json::Value;
use yrs::types::text::{Diff, YChange};
use yrs::{Any, Map, MapRef, Out, ReadTxn, Text, TextRef, Transact};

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
    let mut latest = HashMap::new();
    let mut pending = Vec::new();
    let txn = doc.doc.transact();
    for (story, ids) in paragraphs {
        let Some(text) = story_text(&txn, story) else {
            continue;
        };
        let diffs = text.diff(&txn, YChange::identity);
        let mut lines = Vec::new();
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
            bookmarks(map, &txn, &mut |name, offset| record(name, id, offset));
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
            if let Some(entry) = scan.entries.get(ordinal)
                && let Some(number) = locate(story, &text, id, *base, runs, &txn, entry)
            {
                pending.push((number, &entry.bookmark));
            }
        }
    }
    let numbers = pending
        .into_iter()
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

struct Unit {
    ch: Option<char>,
    at: u32,
    distance: u32,
    blocked: bool,
}

impl Unit {
    fn digit(&self) -> bool {
        self.ch.is_some_and(|ch| ch.is_ascii_digit())
    }
}

fn locate(
    story: &str,
    text: &TextRef,
    id: &str,
    start: u32,
    runs: &[Diff<YChange>],
    txn: &impl ReadTxn,
    entry: &Entry,
) -> Option<Number> {
    let mut units = Vec::new();
    let mut marked: Option<Range<usize>> = None;
    let (mut at, mut distance) = (start, 0);
    for diff in runs {
        let pending = diff
            .attributes
            .as_ref()
            .is_some_and(|a| a.contains_key(crate::INS) || a.contains_key(crate::DEL));
        if let Out::Any(Any::String(value)) = &diff.insert {
            let number = crate::page_numbers::number(diff).filter(|n| n.entry == id);
            for ch in value.chars() {
                if number.as_ref().is_some_and(|n| n.contains(text, txn, at)) {
                    let i = units.len();
                    marked.get_or_insert(i..i).end = i + 1;
                }
                units.push(Unit {
                    ch: Some(ch),
                    at,
                    distance,
                    blocked: pending || ch == '\t',
                });
                let width = ch.len_utf16() as u32;
                at += width;
                if ch != '\t' {
                    distance += width;
                }
            }
            continue;
        }
        let mut ch = Some('\u{fffc}');
        let mut width = 0;
        if let Out::YMap(map) = &diff.insert
            && map_string(map, txn, KIND_KEY).as_deref() == Some("field")
        {
            let display = map_string(map, txn, "displayText").unwrap_or_default();
            let range = StoryRange::new(story, at, at + 1);
            if !pending && let Some(number) = embedded(map, txn, entry, range, &display) {
                return Some(number);
            }
            if display.is_empty() && map.contains_key(txn, "resultProjection") {
                ch = None;
            }
            width = utf16_len(&display);
        }
        units.push(Unit {
            ch,
            at,
            distance,
            blocked: true,
        });
        distance += width;
        at += out_len(&diff.insert);
    }

    let before = entry.start.previous;
    let after = entry.next;
    let widen = |mut span: Range<usize>| {
        if !before.is_some_and(|ch| ch.is_ascii_digit()) {
            while span.start > 0 && units[span.start - 1].digit() {
                span.start -= 1;
            }
        }
        if !after.is_some_and(|ch| ch.is_ascii_digit()) {
            while units.get(span.end).is_some_and(Unit::digit) {
                span.end += 1;
            }
        }
        span
    };
    let span = if let Some(span) = marked {
        widen(span)
    } else {
        let len = entry.cached.chars().count();
        let find = |anchor: u32, right: bool| {
            let i = if right {
                units.partition_point(|u| u.distance < anchor)
            } else if anchor == distance {
                units.len()
            } else {
                units
                    .partition_point(|u| u.distance <= anchor)
                    .checked_sub(1)?
            };
            if units.get(i).map_or(distance, |u| u.distance) != anchor {
                return None;
            }
            let candidate = if right {
                i.saturating_sub(len)..i
            } else {
                i..(i + len).min(units.len())
            };
            let matched = units[candidate.clone()]
                .iter()
                .map(|u| u.ch)
                .eq(entry.cached.chars().map(Some));
            let span = widen(if matched { candidate } else { i..i });
            let left = units[..span.start].iter().rev().find_map(|u| u.ch);
            let right = units[span.end..].iter().find_map(|u| u.ch);
            (left == before && right == after && !units[span.clone()].iter().any(|u| u.blocked))
                .then_some((span, matched))
        };
        let left = find(entry.start.text, false);
        let right = distance
            .checked_sub(entry.after)
            .and_then(|at| find(at, true));
        match (left, right) {
            (Some((a, _)), Some((b, _))) if a == b => a,
            (Some((a, true)), None) | (None, Some((a, true))) => a,
            _ => return None,
        }
    };
    if span.is_empty() || units[span.clone()].iter().any(|u| u.blocked) {
        return None;
    }
    let end = units.get(span.end).map_or(at, |u| u.at);
    Some(Number {
        range: StoryRange::new(story, units[span.start].at, end),
        field: false,
        prefix: String::new(),
        suffix: String::new(),
        shown: units[span].iter().filter_map(|u| u.ch).collect(),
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
