use std::collections::{HashMap, HashSet};
use std::sync::Arc;

use serde::{Deserialize, Deserializer, Serialize};
use serde_json::Value;
use yrs::{Any, Map, Out, ReadTxn, Transact};

use crate::ops::ChunkKind;
use crate::queries::{revision_parts, visit_chunk_revisions};
use crate::{EditingDoc, KIND_KEY, STORIES, live_stories, map_string, story_text};

#[derive(Clone, Debug, Default, PartialEq, Serialize)]
#[serde(into = "AppearanceWire")]
pub enum TrackedChangeAppearance {
    #[default]
    Default,
    Word(Option<Arc<HashMap<String, usize>>>),
}

#[derive(Clone, Copy, Serialize)]
#[serde(rename_all = "camelCase")]
enum AppearanceWire {
    Default,
    Word,
}

impl<'de> Deserialize<'de> for TrackedChangeAppearance {
    fn deserialize<D: Deserializer<'de>>(deserializer: D) -> Result<Self, D::Error> {
        let value = serde_json::Value::deserialize(deserializer)?;
        Ok(if value.as_str() == Some("word") {
            Self::Word(None)
        } else {
            Self::Default
        })
    }
}

impl From<TrackedChangeAppearance> for AppearanceWire {
    fn from(value: TrackedChangeAppearance) -> Self {
        if value.is_word() {
            Self::Word
        } else {
            Self::Default
        }
    }
}

impl TrackedChangeAppearance {
    pub(super) fn is_default(&self) -> bool {
        matches!(self, Self::Default)
    }

    pub(crate) fn is_word(&self) -> bool {
        matches!(self, Self::Word(_))
    }

    pub(crate) fn with_source(&self, doc: &EditingDoc) -> Self {
        match self {
            Self::Word(None) => Self::word_for_doc(doc),
            _ => self.clone(),
        }
    }

    pub(crate) fn word_for_doc(doc: &EditingDoc) -> Self {
        Self::Word(Some(Arc::new(story_revision_authors(doc))))
    }

    pub(super) fn author_color(&self, author: Option<&str>) -> &'static str {
        author_color(self.authors(), author)
    }

    pub(super) fn renumbering_color(&self) -> &'static str {
        renumbering_color(self.authors())
    }

    fn authors(&self) -> Option<&HashMap<String, usize>> {
        match self {
            Self::Default => None,
            Self::Word(authors) => authors.as_deref(),
        }
    }
}

fn story_revision_authors(doc: &EditingDoc) -> HashMap<String, usize> {
    let txn = doc.yrs_doc().transact();
    let Some(stories) = txn.get_map(STORIES) else {
        return HashMap::new();
    };
    let mut ids: Vec<_> = live_stories(&stories, &txn).map(|(id, _)| id).collect();
    ids.sort_by_key(|&id| {
        let (prefix, suffix) = id.split_once(':').unwrap_or((id, ""));
        let number = suffix.parse::<i64>().ok();
        let group = match prefix {
            "body" if id == "body" => 0,
            "hf" if !suffix.is_empty() && !suffix.contains(':') => 1,
            "fn" if number.is_some() => 2,
            "en" if number.is_some() => 3,
            _ => 4,
        };
        (group, number, id)
    });
    let mut slots = HashMap::new();
    let mut visited = HashSet::new();
    for id in ids {
        visit_story(doc, &txn, id, &mut visited, &mut |author| {
            register_author(&mut slots, author);
        });
    }
    slots
}

fn visit_story<T: ReadTxn>(
    doc: &EditingDoc,
    txn: &T,
    id: &str,
    visited: &mut HashSet<String>,
    visit: &mut impl FnMut(String),
) {
    if !visited.insert(id.to_owned()) {
        return;
    }
    let Some(story) = story_text(txn, id) else {
        return;
    };
    for chunk in doc.chunk_snapshot(id, &story, txn).iter() {
        visit_chunk_revisions(chunk, txn, |_, (_, author, _)| visit(author));
        if matches!(&chunk.kind, ChunkKind::Pilcrow(_)) {
            for key in [crate::INS, crate::DEL] {
                if let Some((_, author, _)) = chunk.attrs.get(key).and_then(revision_parts) {
                    visit(author);
                }
            }
        }
        let ChunkKind::Embed(Some(map)) = &chunk.kind else {
            continue;
        };
        if map_string(map, txn, KIND_KEY).as_deref() == Some("table") {
            if let Some(Out::Any(Any::Map(props))) = map.get(txn, "tblPr") {
                visit_properties(&props, &[], "tblPrChange", visit);
            }
            if let Some(Out::Any(Any::Array(rows))) = map.get(txn, "rows") {
                for row in rows.iter().filter_map(super::any_map) {
                    if let Some(props) = row.get("trPr").and_then(super::any_map) {
                        visit_properties(props, &["trIns", "trDel"], "trPrChange", visit);
                    }
                    let Some(Any::Array(cells)) = row.get("cells") else {
                        continue;
                    };
                    for cell in cells.iter().filter_map(super::any_map) {
                        if let Some(props) = cell.get("tcPr").and_then(super::any_map) {
                            visit_properties(props, &["cellMarker"], "tcPrChange", visit);
                        }
                        if let Some(Any::String(story)) = cell.get("story") {
                            visit_story(doc, txn, story, visited, visit);
                        }
                    }
                }
            }
        }
        for key in ["shapeJson", "textBoxJson"] {
            if let Some(Out::Any(Any::String(json))) = map.get(txn, key)
                && let Ok(value) =
                    docx_parse::json::reparse_scanned_model(&json, doc.package_depth.get())
            {
                visit_drawing(&value, visit);
            }
        }
    }
}

fn visit_properties(
    props: &HashMap<String, Any>,
    stamp_keys: &[&str],
    changes_key: &str,
    visit: &mut impl FnMut(String),
) {
    let changes = match props.get(changes_key) {
        Some(Any::Array(changes)) => &changes[..],
        _ => &[],
    };
    for (_, author, _) in stamp_keys
        .iter()
        .filter_map(|&key| props.get(key))
        .chain(changes)
        .filter_map(revision_parts)
    {
        visit(author);
    }
}

fn visit_drawing(value: &Value, visit: &mut impl FnMut(String)) {
    if let Some(children) = value.as_array() {
        for child in children {
            visit_drawing(child, visit);
        }
        return;
    }
    let stamps = [
        &value["pPrIns"],
        &value["pPrDel"],
        &value["structuralChange"]["info"],
        &value["info"],
    ];
    let changes = value["propertyChanges"].as_array().into_iter().flatten();
    for author in stamps
        .into_iter()
        .chain(changes.map(|change| &change["info"]))
        .filter_map(|stamp| stamp["author"].as_str())
    {
        visit(author.to_owned());
    }
    for key in [
        "textBody", "content", "rows", "cells", "shape", "textBox", "children", "scene", "root",
    ] {
        if let Some(child) = value.get(key) {
            visit_drawing(child, visit);
        }
    }
}

fn register_author(slots: &mut HashMap<String, usize>, author: String) {
    let author = if author.trim().is_empty() {
        "Unknown".to_owned()
    } else {
        author
    };
    let next = slots.len();
    slots.entry(author).or_insert(next);
}

/// Word's 20 by-author colors, taken in the order authors first appear.
const AUTHOR_PALETTE: [&str; 20] = [
    "#D13438", "#0078D4", "#5C2E91", "#498205", "#CC3595", "#7160E8", "#038387", "#6D5700",
    "#CF0F1F", "#4E6AED", "#B146C2", "#394146", "#0B6A0B", "#CA5010", "#750B1C", "#5D5A58",
    "#881798", "#69797E", "#005B70", "#8E562E",
];

pub(super) const MOVE_COLOR: &str = "#2C6234";

fn author_color(authors: Option<&HashMap<String, usize>>, author: Option<&str>) -> &'static str {
    let author = author
        .filter(|name| !name.trim().is_empty())
        .unwrap_or("Unknown");
    let index = authors
        .and_then(|authors| authors.get(author).copied())
        .unwrap_or_else(|| {
            let first = authors.map_or(0, HashMap::len);
            let first = if first < AUTHOR_PALETTE.len() {
                first
            } else {
                0
            };
            first + fnv1a(author) as usize % (AUTHOR_PALETTE.len() - first)
        });
    AUTHOR_PALETTE[index % AUTHOR_PALETTE.len()]
}

/// Word attributes list renumbering to "Unknown", registered after the document's authors.
fn renumbering_color(authors: Option<&HashMap<String, usize>>) -> &'static str {
    let index = authors.map_or(0, |authors| {
        authors.get("Unknown").copied().unwrap_or(authors.len())
    });
    AUTHOR_PALETTE[index % AUTHOR_PALETTE.len()]
}

fn fnv1a(text: &str) -> u32 {
    text.bytes().fold(0x811c_9dc5, |hash, byte| {
        (hash ^ u32::from(byte)).wrapping_mul(0x0100_0193)
    })
}

#[cfg(test)]
mod tests {
    use super::*;

    fn author_slots(authors: impl IntoIterator<Item = String>) -> HashMap<String, usize> {
        let mut slots = HashMap::new();
        for author in authors {
            register_author(&mut slots, author);
        }
        slots
    }

    #[test]
    fn authors_take_palette_slots_in_order_and_cycle() {
        let authors = author_slots((0..21).map(|index| format!("A{index}")));
        assert_eq!(author_color(Some(&authors), Some("A0")), "#D13438");
        assert_eq!(author_color(Some(&authors), Some("A1")), "#0078D4");
        assert_eq!(author_color(Some(&authors), Some("A19")), "#8E562E");
        assert_eq!(author_color(Some(&authors), Some("A20")), "#D13438");
    }

    #[test]
    fn missing_and_unlisted_authors_resolve_stably() {
        let authors = author_slots(["Unknown", "B"].map(str::to_owned));
        assert_eq!(author_color(Some(&authors), None), "#D13438");
        assert_eq!(author_color(Some(&authors), Some("")), "#D13438");
        assert_eq!(author_color(Some(&authors), Some("B")), "#0078D4");
        assert_eq!(author_color(Some(&authors), Some("Pat")), "#B146C2");
        let full = author_slots((0..20).map(|index| format!("A{index}")));
        assert_eq!(author_color(Some(&full), Some("Pat")), "#005B70");
    }

    #[test]
    fn renumbering_takes_the_slot_after_the_document_authors() {
        assert_eq!(
            renumbering_color(Some(&author_slots(["A".to_owned()]))),
            "#0078D4"
        );
        assert_eq!(
            renumbering_color(Some(&author_slots(["Unknown", "A"].map(str::to_owned)))),
            "#D13438"
        );
    }
}
