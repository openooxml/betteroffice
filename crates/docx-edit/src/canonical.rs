//! Deterministic `canonical-stream-v1` projection: one story's semantic
//! content rendered to bytes that any implementation can reproduce exactly.
//!
//! Byte format:
//!
//! 1. UTF-8 `canonical-stream-v1`, then LF (`0x0a`).
//! 2. One compact JSON object per item, each followed by LF (the final item
//!    included). Items are externally tagged:
//!    `{"CharItem":{"ch":"x","marks":{…}}}`, `{"ParaMark":{"ppr":{…}}}`,
//!    `{"Table":{"tblPr":{…},"grid":[…],"rows":[…]}}`,
//!    `{"Embed":{"kind":"break","payload":{…}}}`, `{"OpaqueBlk":{"blob":…}}`.
//! 3. Object keys at every depth are in Rust `str`/`BTreeMap` lexicographic
//!    order; arrays keep their input order. JSON is compact and uses
//!    `serde_json`'s escaping and number formatting.
//! 4. `null` (including yrs `Any::Undefined`) is stripped from objects at every
//!    depth. A null ARRAY slot survives, because removing it would shift the
//!    positions after it; an opaque blob may itself be `null`, because that
//!    field cannot be made absent.
//!
//! Text projects one [`CanonicalItem::CharItem`] per Unicode scalar (Rust
//! `char`) — never per UTF-16 code unit and never coalesced into runs; a tab is
//! an ordinary `"\t"` item. [`CanonicalItem::ParaMark`] excludes the pilcrow's
//! `_kind` discriminator, its volatile `paraId` and its paragraph identity
//! bindings, so two documents that differ only in paragraph identities
//! project identical bytes. Every
//! other atom — hard breaks, native `noteRef` anchors — is an
//! [`CanonicalItem::Embed`] whose `_kind` becomes `kind` and whose remaining
//! entries become `payload`.
//!
//! Comments project as presence and grouping, never identity: a char item
//! fully covered by a comment's resolved anchors carries a sorted `commentIds`
//! array of per-story ORDINALS. Ordinals rank the covering comments by their
//! covered story units (UTF-16 units, every embed counting one) compared
//! lexicographically, so volatile comment keys never reach the stream — the
//! same rule as the excluded `paraId`. The field is omitted when empty, so an
//! uncommented story projects exactly as if comments did not exist. Anchors
//! that no longer resolve, resolve empty, or belong to another story are
//! skipped.
//!
//! [`CanonicalItem::OpaqueBlk`] is part of the byte vocabulary, but the editing
//! schema carries no opaque-block discriminator, so [`project_story`] never
//! emits one.

use std::collections::{BTreeMap, HashMap};
use std::io::Write;

use serde_json::{Map as JsonMap, Value};
use yrs::types::{ToJson, text::YChange};
use yrs::{Any, Map, MapRef, Out, ReadTxn, Text, Transact};

use crate::identity::{OOXML_PARA_ID, PARA_ORIGIN, SOURCE_PARA_ID};
use crate::op::OpError;
use crate::sticky_positions::sticky_offset;
use crate::{EditingDoc, KIND_KEY, PARA_ID, is_pilcrow, map_string, story_ref};

const VERSION: &str = "canonical-stream-v1";

/// One semantic canonical-stream unit.
#[derive(Clone, Debug, PartialEq)]
pub enum CanonicalItem {
    /// One Unicode scalar of story text and its active formatting attributes.
    /// `comment_ids` carries the sorted per-story ordinals of the comments covering
    /// this scalar (empty and omitted from the wire bytes when uncommented).
    CharItem {
        ch: String,
        marks: BTreeMap<String, Value>,
        comment_ids: Vec<u64>,
    },
    /// One paragraph boundary and its authored properties, excluding `_kind` and `paraId`.
    ParaMark { ppr: BTreeMap<String, Value> },
    /// One native table structure. Cell story references are volatile identity
    /// and are removed; each cell's authored content projects in its own story.
    Table {
        tbl_pr: Value,
        grid: Value,
        rows: Value,
    },
    /// A non-pilcrow inline atom. The `_kind` discriminator is not duplicated in `payload`.
    Embed {
        kind: String,
        payload: BTreeMap<String, Value>,
    },
    /// Sealed block JSON, projected verbatim apart from the shared null strip.
    OpaqueBlk { blob: Value },
}

/// Projects one yrs story into canonical semantic units, in story order.
///
/// Errors only when `story_id` is not a story of `doc`.
pub fn project_story(doc: &EditingDoc, story_id: &str) -> Result<Vec<CanonicalItem>, OpError> {
    let mut items = Vec::new();
    visit_story(doc, story_id, &mut items)?;
    Ok(items)
}

/// Receives a story's canonical content in order: each text run whole, with its
/// marks and first story unit, and every other item as built.
trait StorySink {
    fn text(
        &mut self,
        text: &str,
        marks: BTreeMap<String, Value>,
        unit: u32,
        comments: &[Vec<(u32, u32)>],
    );
    fn item(&mut self, item: CanonicalItem);
    /// A block that stands between paragraphs, such as a table.
    fn block(&mut self, item: CanonicalItem) {
        self.item(item);
    }
    /// Ends the paragraph whose session key is `para_id` with its mark.
    fn paragraph_end(&mut self, _para_id: Option<String>, mark: CanonicalItem) {
        self.item(mark);
    }
}

impl StorySink for Vec<CanonicalItem> {
    fn text(
        &mut self,
        text: &str,
        marks: BTreeMap<String, Value>,
        mut unit: u32,
        comments: &[Vec<(u32, u32)>],
    ) {
        for ch in text.chars() {
            let width = ch.len_utf16() as u32;
            self.push(CanonicalItem::CharItem {
                ch: ch.to_string(),
                marks: marks.clone(),
                comment_ids: covering_ordinals(comments, unit, width),
            });
            unit += width;
        }
    }

    fn item(&mut self, item: CanonicalItem) {
        self.push(item);
    }
}

fn visit_story(
    doc: &EditingDoc,
    story_id: &str,
    items: &mut impl StorySink,
) -> Result<(), OpError> {
    let txn = doc.yrs_doc().transact();
    let story = match story_ref(&txn, story_id) {
        Ok(story) => story,
        Err(crate::EditError::CellHasNoStory(_)) => {
            let cell = crate::empty_cells::EmptyCell::new(story_id);
            return visit_story(cell.doc(), story_id, items);
        }
        Err(error) => return Err(error.into()),
    };
    let comment_groups = story_comment_groups(&txn, story_id);
    // The running UTF-16 story-unit index (every embed, pilcrows included, = 1),
    // used to test each scalar against the resolved comment intervals.
    let mut unit = 0_u32;

    for diff in story.diff(&txn, YChange::identity) {
        match diff.insert {
            Out::Any(Any::String(text)) => {
                let marks = canonical_attrs(diff.attributes.as_deref());
                items.text(&text, marks, unit, &comment_groups);
                unit += text.encode_utf16().count() as u32;
            }
            Out::YMap(map) if is_pilcrow(&map, &txn) => {
                let para_id = map_string(&map, &txn, PARA_ID);
                items.paragraph_end(
                    para_id,
                    CanonicalItem::ParaMark {
                        ppr: canonical_shared_map(
                            &map,
                            &txn,
                            &[
                                KIND_KEY,
                                PARA_ID,
                                OOXML_PARA_ID,
                                SOURCE_PARA_ID,
                                PARA_ORIGIN,
                            ],
                        ),
                    },
                );
                unit += 1;
            }
            Out::YMap(map) if map_string(&map, &txn, KIND_KEY).as_deref() == Some("table") => {
                items.block(canonical_table(&map, &txn));
                unit += 1;
            }
            Out::YMap(map) if map_string(&map, &txn, KIND_KEY).as_deref() == Some("blockSdt") => {
                // The child-story key is stable plumbing identity, not authored
                // content (same rule as table-cell story references).
                items.block(CanonicalItem::Embed {
                    kind: "blockSdt".to_owned(),
                    payload: canonical_shared_map(&map, &txn, &[KIND_KEY, "story"]),
                });
                unit += 1;
            }
            Out::YMap(map) => {
                items.item(canonical_embed(
                    map_string(&map, &txn, KIND_KEY).unwrap_or_default(),
                    canonical_shared_map(&map, &txn, &[KIND_KEY]),
                ));
                unit += 1;
            }
            Out::Any(Any::Map(map)) => {
                let kind = match map.get(KIND_KEY) {
                    Some(Any::String(value)) => value.to_string(),
                    _ => String::new(),
                };
                items.item(canonical_embed(kind, canonical_any_map(&map, &[KIND_KEY])));
                unit += 1;
            }
            other => {
                // Preserve deterministic identity for non-map atoms.
                let mut payload = BTreeMap::new();
                if let Some(value) = canonical_out(other, &txn) {
                    payload.insert("value".to_owned(), value);
                }
                items.item(CanonicalItem::Embed {
                    kind: String::new(),
                    payload,
                });
                unit += 1;
            }
        }
    }

    Ok(())
}

fn canonical_embed(kind: String, mut payload: BTreeMap<String, Value>) -> CanonicalItem {
    if kind == "opaqueDrawing" {
        payload.remove("preview");
        payload.remove("previews");
        payload.remove("textBoxJson");
    } else if kind == "sdt"
        && let Some(content) = payload.get_mut("content")
    {
        exclude_inline_opaque_previews(content);
    }
    CanonicalItem::Embed { kind, payload }
}

fn exclude_inline_opaque_previews(content: &mut Value) {
    let Some(items) = content.as_array_mut() else {
        return;
    };
    for item in items {
        let kind = item.get("kind").and_then(Value::as_str).map(str::to_owned);
        let Some(payload) = item.get_mut("payload").and_then(Value::as_object_mut) else {
            continue;
        };
        match kind.as_deref() {
            Some("opaqueDrawing") => {
                payload.remove("preview");
                payload.remove("previews");
                payload.remove("textBoxJson");
            }
            Some("sdt") => {
                if let Some(content) = payload.get_mut("content") {
                    exclude_inline_opaque_previews(content);
                }
            }
            _ => {}
        }
    }
}

fn canonical_table<T: ReadTxn>(map: &MapRef, txn: &T) -> CanonicalItem {
    let object = || Value::Object(JsonMap::new());
    let array = || Value::Array(Vec::new());
    let tbl_pr = map
        .get(txn, "tblPr")
        .and_then(|value| canonical_out(value, txn))
        .unwrap_or_else(object);
    let grid = map
        .get(txn, "grid")
        .and_then(|value| canonical_out(value, txn))
        .unwrap_or_else(array);
    let mut rows = map
        .get(txn, "rows")
        .and_then(|value| canonical_out(value, txn))
        .unwrap_or_else(array);
    exclude_cell_story_ids(&mut rows);
    CanonicalItem::Table { tbl_pr, grid, rows }
}

fn exclude_cell_story_ids(rows: &mut Value) {
    let Value::Array(rows) = rows else {
        return;
    };
    for row in rows {
        let Some(cells) = row.get_mut("cells").and_then(Value::as_array_mut) else {
            continue;
        };
        for cell in cells {
            if let Value::Object(cell) = cell {
                cell.remove("story");
            }
        }
    }
}

/// Resolves the comments anchored in `story_id` to ordinal-ordered interval
/// lists: the index is the comment's per-story ordinal, the value its merged,
/// sorted `[start, end)` UTF-16 story-unit intervals. Ordinals come from
/// comparing covered story units lexicographically, never from comment keys.
fn story_comment_groups<T: ReadTxn>(txn: &T, story_id: &str) -> Vec<Vec<(u32, u32)>> {
    let mut groups: Vec<(Vec<u32>, Vec<(u32, u32)>)> = story_comment_anchors(txn, story_id)
        .into_values()
        .filter_map(|anchors| {
            let intervals: Vec<(u32, u32)> = anchors
                .into_iter()
                .filter(|(start, end)| start < end)
                .collect();
            if intervals.is_empty() {
                return None;
            }
            let intervals = merge_intervals(intervals);
            let covered = intervals
                .iter()
                .flat_map(|&(start, end)| start..end)
                .collect();
            Some((covered, intervals))
        })
        .collect();
    // Lexicographic covered-unit order; ties (identical coverage) are interchangeable
    // in the projection, so any stable outcome is deterministic.
    groups.sort_by(|left, right| left.0.cmp(&right.0));
    groups.into_iter().map(|(_, intervals)| intervals).collect()
}

/// Each comment anchored in `story_id`, by comment key, with the sorted
/// `(start, end)` UTF-16 story-unit offsets its anchors there resolve to,
/// carets included.
pub(crate) fn story_comment_anchors<T: ReadTxn>(
    txn: &T,
    story_id: &str,
) -> BTreeMap<String, Vec<(u32, u32)>> {
    decoded_comment_anchors(txn, Some(story_id))
        .get(story_id)
        .map(|anchors| resolve_comment_anchors(txn, anchors))
        .unwrap_or_default()
}

/// The decoded anchors of each comment in one story, by comment key.
pub(crate) type CommentAnchors = BTreeMap<String, Vec<crate::CommentAnchor>>;

/// Every decodable comment anchor, by story.
pub(crate) fn comment_anchors_by_story<T: ReadTxn>(txn: &T) -> HashMap<String, CommentAnchors> {
    decoded_comment_anchors(txn, None)
}

fn decoded_comment_anchors<T: ReadTxn>(
    txn: &T,
    story_id: Option<&str>,
) -> HashMap<String, CommentAnchors> {
    let mut by_story: HashMap<String, CommentAnchors> = HashMap::new();
    let Some(comments) = txn.get_map(crate::COMMENTS) else {
        return by_story;
    };
    for (key, value) in comments.iter(txn) {
        let Out::YMap(comment) = value else {
            continue;
        };
        let Some(Out::Any(Any::Array(anchors))) = comment.get(txn, "anchors") else {
            continue;
        };
        for encoded in anchors.iter() {
            let Ok(anchor) = crate::decode_anchor(encoded) else {
                continue;
            };
            if story_id.is_some_and(|story_id| anchor.story != story_id) {
                continue;
            }
            by_story
                .entry(anchor.story.clone())
                .or_default()
                .entry(key.to_owned())
                .or_default()
                .push(anchor);
        }
    }
    by_story
}

/// [`story_comment_anchors`] of the story whose [`comment_anchors_by_story`] are `anchors`.
pub(crate) fn resolve_comment_anchors<T: ReadTxn>(
    txn: &T,
    anchors: &CommentAnchors,
) -> BTreeMap<String, Vec<(u32, u32)>> {
    anchors
        .iter()
        .filter_map(|(key, anchors)| {
            let mut offsets: Vec<(u32, u32)> = Vec::new();
            for anchor in anchors {
                if let (Some(start), Some(end)) = (
                    sticky_offset(&anchor.start, txn),
                    sticky_offset(&anchor.end, txn),
                ) {
                    offsets.push((start.index, end.index));
                }
            }
            if offsets.is_empty() {
                return None;
            }
            offsets.sort_unstable();
            Some((key.clone(), offsets))
        })
        .collect()
}

/// Merges sorted-or-unsorted intervals, coalescing overlapping AND adjacent spans.
fn merge_intervals(mut intervals: Vec<(u32, u32)>) -> Vec<(u32, u32)> {
    intervals.sort_unstable();
    let mut merged: Vec<(u32, u32)> = Vec::with_capacity(intervals.len());
    for (start, end) in intervals {
        match merged.last_mut() {
            Some(last) if start <= last.1 => last.1 = last.1.max(end),
            _ => merged.push((start, end)),
        }
    }
    merged
}

/// The sorted ordinals of every comment group fully covering `[unit, unit + width)`.
fn covering_ordinals(groups: &[Vec<(u32, u32)>], unit: u32, width: u32) -> Vec<u64> {
    groups
        .iter()
        .enumerate()
        .filter(|(_, intervals)| {
            intervals
                .iter()
                .any(|&(start, end)| start <= unit && unit + width <= end)
        })
        .map(|(ordinal, _)| ordinal as u64)
        .collect()
}

/// Serializes canonical items to the exact `canonical-stream-v1` bytes
/// documented at the top of this module.
pub fn to_canonical_bytes(items: &[CanonicalItem]) -> Vec<u8> {
    let mut bytes = Vec::new();
    write_stream(&mut bytes, items);
    bytes
}

fn write_stream(out: &mut impl Write, items: &[CanonicalItem]) {
    write_bytes(out, VERSION.as_bytes());
    write_bytes(out, b"\n");
    for item in items {
        write_item(out, item);
    }
}

fn write_item(out: &mut impl Write, item: &CanonicalItem) {
    serde_json::to_writer(&mut *out, &canonical_item_value(item))
        .expect("canonical items contain only JSON values");
    write_bytes(out, b"\n");
}

fn write_bytes(out: &mut impl Write, bytes: &[u8]) {
    out.write_all(bytes)
        .expect("canonical stream sinks do not fail");
}

/// 64-bit FNV-1a, fed the stream bytes as they are produced.
struct Fnv(u64);

impl Fnv {
    const OFFSET_BASIS: u64 = 0xcbf2_9ce4_8422_2325;
    const PRIME: u64 = 0x0000_0100_0000_01b3;

    fn new() -> Self {
        Self(Self::OFFSET_BASIS)
    }
}

impl Write for Fnv {
    fn write(&mut self, bytes: &[u8]) -> std::io::Result<usize> {
        for &byte in bytes {
            self.0 = (self.0 ^ u64::from(byte)).wrapping_mul(Self::PRIME);
        }
        Ok(bytes.len())
    }

    fn flush(&mut self) -> std::io::Result<()> {
        Ok(())
    }
}

/// Stable 64-bit FNV-1a over [`to_canonical_bytes`].
pub fn checksum(items: &[CanonicalItem]) -> u64 {
    let mut hash = Fnv::new();
    write_stream(&mut hash, items);
    hash.0
}

/// Hashes the stream of one story as it is projected: a text run's marks are
/// serialized once and its character lines go straight into the hash, so
/// memory stays flat in the story's length.
struct ChecksumSink(Fnv);

impl ChecksumSink {
    fn chars(
        &mut self,
        text: &str,
        marks: &BTreeMap<String, Value>,
        mut unit: u32,
        mut comment_ids: impl FnMut(u32, u32) -> Vec<u64>,
    ) {
        let marks = serde_json::to_vec(&canonical_map(marks))
            .expect("canonical marks contain only JSON values");
        let mut scalar = [0_u8; 4];
        for ch in text.chars() {
            let width = ch.len_utf16() as u32;
            let out = &mut self.0;
            write_bytes(out, b"{\"CharItem\":{\"ch\":");
            serde_json::to_writer(&mut *out, &*ch.encode_utf8(&mut scalar))
                .expect("a scalar serializes to JSON");
            let ids = comment_ids(unit, width);
            if !ids.is_empty() {
                write_bytes(out, b",\"commentIds\":");
                serde_json::to_writer(&mut *out, &ids).expect("ordinals serialize to JSON");
            }
            write_bytes(out, b",\"marks\":");
            write_bytes(out, &marks);
            write_bytes(out, b"}}\n");
            unit += width;
        }
    }
}

impl StorySink for ChecksumSink {
    fn text(
        &mut self,
        text: &str,
        marks: BTreeMap<String, Value>,
        unit: u32,
        comments: &[Vec<(u32, u32)>],
    ) {
        self.chars(text, &marks, unit, |unit, width| {
            covering_ordinals(comments, unit, width)
        });
    }

    fn item(&mut self, item: CanonicalItem) {
        write_item(&mut self.0, &item);
    }
}

/// Each paragraph of a story by session key, with the checksum of its own content and mark.
/// Blocks between paragraphs are left out and comment ordinals are local to the paragraph.
pub(crate) fn paragraph_checksums(
    doc: &EditingDoc,
    story_id: &str,
) -> Result<Vec<(String, u64)>, OpError> {
    struct Paragraphs {
        current: ChecksumSink,
        comments: BTreeMap<u64, u64>,
        done: Vec<(String, u64)>,
    }
    impl StorySink for Paragraphs {
        fn text(
            &mut self,
            text: &str,
            marks: BTreeMap<String, Value>,
            unit: u32,
            comments: &[Vec<(u32, u32)>],
        ) {
            let local = &mut self.comments;
            self.current.chars(text, &marks, unit, |unit, width| {
                let mut ids: Vec<u64> = covering_ordinals(comments, unit, width)
                    .into_iter()
                    .map(|ordinal| {
                        let next = local.len() as u64;
                        *local.entry(ordinal).or_insert(next)
                    })
                    .collect();
                ids.sort_unstable();
                ids
            });
        }

        fn item(&mut self, item: CanonicalItem) {
            self.current.item(item);
        }

        fn block(&mut self, _item: CanonicalItem) {}

        fn paragraph_end(&mut self, para_id: Option<String>, mark: CanonicalItem) {
            self.current.item(mark);
            let sum = std::mem::replace(&mut self.current, ChecksumSink(Fnv::new()));
            self.comments.clear();
            if let Some(para_id) = para_id {
                self.done.push((para_id, (sum.0).0));
            }
        }
    }
    let mut sink = Paragraphs {
        current: ChecksumSink(Fnv::new()),
        comments: BTreeMap::new(),
        done: Vec::new(),
    };
    visit_story(doc, story_id, &mut sink)?;
    Ok(sink.done)
}

/// Projects and checksums one story in a single convenience call.
pub fn story_checksum(doc: &EditingDoc, story_id: &str) -> Result<u64, OpError> {
    let mut sink = ChecksumSink(Fnv::new());
    write_bytes(&mut sink.0, VERSION.as_bytes());
    write_bytes(&mut sink.0, b"\n");
    visit_story(doc, story_id, &mut sink)?;
    Ok((sink.0).0)
}

fn canonical_attrs(attrs: Option<&yrs::types::Attrs>) -> BTreeMap<String, Value> {
    attrs
        .into_iter()
        .flat_map(|attrs| attrs.iter())
        .filter_map(|(key, value)| canonical_any(value).map(|value| (key.to_string(), value)))
        .collect()
}

fn canonical_shared_map<T: ReadTxn>(
    map: &MapRef,
    txn: &T,
    excluded: &[&str],
) -> BTreeMap<String, Value> {
    map.iter(txn)
        .filter_map(|(key, value)| {
            if excluded.contains(&key) {
                return None;
            }
            canonical_out(value, txn).map(|value| (key.to_string(), value))
        })
        .collect()
}

fn canonical_any_map(
    map: &std::collections::HashMap<String, Any>,
    excluded: &[&str],
) -> BTreeMap<String, Value> {
    map.iter()
        .filter_map(|(key, value)| {
            if excluded.contains(&key.as_str()) {
                None
            } else {
                canonical_any(value).map(|value| (key.clone(), value))
            }
        })
        .collect()
}

fn canonical_any(value: &Any) -> Option<Value> {
    let value: Value = serde_json::to_string(value)
        .ok()
        .and_then(|s| serde_json::from_str(&s).ok())
        .expect("yrs Any serializes to JSON");
    normalize_value(&value)
}

fn canonical_out<T: ReadTxn>(value: Out, txn: &T) -> Option<Value> {
    canonical_any(&value.to_json(txn))
}

fn normalize_value(value: &Value) -> Option<Value> {
    match value {
        Value::Null => None,
        Value::Array(values) => Some(Value::Array(
            values
                .iter()
                .map(|value| normalize_value(value).unwrap_or(Value::Null))
                .collect(),
        )),
        Value::Object(values) => {
            let sorted: BTreeMap<String, Value> = values
                .iter()
                .filter_map(|(key, value)| normalize_value(value).map(|value| (key.clone(), value)))
                .collect();
            Some(Value::Object(sorted.into_iter().collect()))
        }
        value => Some(value.clone()),
    }
}

fn canonical_map(values: &BTreeMap<String, Value>) -> Value {
    let values: JsonMap<String, Value> = values
        .iter()
        .filter_map(|(key, value)| normalize_value(value).map(|value| (key.clone(), value)))
        .collect();
    Value::Object(values)
}

fn object(entries: impl IntoIterator<Item = (String, Value)>) -> Value {
    let sorted: BTreeMap<String, Value> = entries.into_iter().collect();
    Value::Object(sorted.into_iter().collect())
}

fn canonical_item_value(item: &CanonicalItem) -> Value {
    match item {
        CanonicalItem::CharItem {
            ch,
            marks,
            comment_ids,
        } => {
            let mut entries = vec![
                ("ch".to_owned(), Value::String(ch.clone())),
                ("marks".to_owned(), canonical_map(marks)),
            ];
            if !comment_ids.is_empty() {
                entries.push((
                    "commentIds".to_owned(),
                    Value::Array(comment_ids.iter().map(|id| Value::from(*id)).collect()),
                ));
            }
            object([("CharItem".to_owned(), object(entries))])
        }
        CanonicalItem::ParaMark { ppr } => object([(
            "ParaMark".to_owned(),
            object([("ppr".to_owned(), canonical_map(ppr))]),
        )]),
        CanonicalItem::Table { tbl_pr, grid, rows } => object([(
            "Table".to_owned(),
            object([
                ("tblPr".to_owned(), tbl_pr.clone()),
                ("grid".to_owned(), grid.clone()),
                ("rows".to_owned(), rows.clone()),
            ]),
        )]),
        CanonicalItem::Embed { kind, payload } => object([(
            "Embed".to_owned(),
            object([
                ("kind".to_owned(), Value::String(kind.clone())),
                ("payload".to_owned(), canonical_map(payload)),
            ]),
        )]),
        CanonicalItem::OpaqueBlk { blob } => object([(
            "OpaqueBlk".to_owned(),
            object([(
                "blob".to_owned(),
                normalize_value(blob).unwrap_or(Value::Null),
            )]),
        )]),
    }
}

#[cfg(test)]
mod tests {
    use std::collections::HashMap;
    use std::sync::Arc;

    use yrs::Any;
    use yrs::types::Attrs;

    use super::*;
    use crate::{
        ColorPatch, EditCtx, FormatPolicy, InlineFormatDelta, MergeDirection, Patch, Position,
        RawOp, SimpleFormat, StoryRange,
    };

    const DATE: &str = "2026-07-13T12:00:00Z";

    fn direct() -> EditCtx {
        EditCtx::local("Ada", DATE)
    }

    #[test]
    fn opaque_drawing_preview_does_not_change_stream_or_checksum() {
        fn opaque_story(
            shared: bool,
            control_depth: usize,
            xml: &str,
            preview: Option<Value>,
            multiple: bool,
        ) -> EditingDoc {
            let mut kind = "opaqueDrawing";
            let mut payload = serde_json::json!({ "kind": "object", "xml": xml });
            if let Some(preview) = preview {
                payload.as_object_mut().unwrap().insert(
                    if multiple { "previews" } else { "preview" }.to_owned(),
                    if multiple {
                        serde_json::json!([preview])
                    } else {
                        preview
                    },
                );
            }
            for _ in 0..control_depth {
                payload = serde_json::json!({
                    "propertiesJson": "{}",
                    "content": [{ "kind": kind, "payload": payload, "attrs": {} }]
                });
                kind = "sdt";
            }
            let doc = EditingDoc::new(44);
            doc.create_story("body", "", "Normal", "left").unwrap();
            if shared {
                doc.apply_raw_ops(
                    "body",
                    vec![RawOp::InsertEmbed {
                        index: 0,
                        kind: kind.to_owned(),
                        payload: payload
                            .as_object()
                            .unwrap()
                            .iter()
                            .map(|(key, value)| {
                                (key.clone(), Any::from_json(&value.to_string()).unwrap())
                            })
                            .collect(),
                        attrs: Attrs::new(),
                    }],
                    &direct(),
                )
                .unwrap();
            } else {
                payload
                    .as_object_mut()
                    .unwrap()
                    .insert(KIND_KEY.to_owned(), Value::from(kind));
                let mut txn = doc.yrs_doc().transact_mut();
                let story = story_ref(&txn, "body").unwrap();
                story.insert_embed(&mut txn, 0, Any::from_json(&payload.to_string()).unwrap());
            }
            doc
        }

        const XML: &str = r#"<w:object><o:OLEObject Type="Embed"/></w:object>"#;
        for shared in [false, true] {
            for control_depth in 0..=2 {
                let original = opaque_story(shared, control_depth, XML, None, false);
                let original_items = project_story(&original, "body").unwrap();
                let original_bytes = to_canonical_bytes(&original_items);
                let original_checksum = story_checksum(&original, "body").unwrap();
                for preview in [
                    serde_json::json!({
                        "width": 96,
                        "height": 48,
                        "rId": "rIdImage",
                        "src": "data:image/png;base64,AA=="
                    }),
                    serde_json::json!({
                        "width": 192,
                        "height": 96,
                        "rId": "rIdRefreshed",
                        "src": "data:image/png;base64,AQ=="
                    }),
                ] {
                    for multiple in [false, true] {
                        let refreshed = opaque_story(
                            shared,
                            control_depth,
                            XML,
                            Some(preview.clone()),
                            multiple,
                        );
                        let refreshed_items = project_story(&refreshed, "body").unwrap();
                        assert_eq!(original_items, refreshed_items);
                        assert_eq!(original_bytes, to_canonical_bytes(&refreshed_items));
                        assert_eq!(
                            original_checksum,
                            story_checksum(&refreshed, "body").unwrap()
                        );
                    }
                }
                let changed = opaque_story(
                    shared,
                    control_depth,
                    r#"<w:object><o:OLEObject Type="Link"/></w:object>"#,
                    None,
                    false,
                );
                assert_ne!(original_items, project_story(&changed, "body").unwrap());
                assert_ne!(original_checksum, story_checksum(&changed, "body").unwrap());
            }
        }
    }

    #[test]
    fn table_structure_matches_canonical_golden_and_excludes_cell_story_ids() {
        let doc = EditingDoc::new(40);
        doc.create_story("body", "", "Normal", "left").unwrap();
        doc.apply_raw_ops(
            "body",
            vec![
                RawOp::Delete { index: 0, len: 1 },
                RawOp::InsertEmbed {
                    index: 0,
                    kind: "table".to_owned(),
                    payload: vec![
                        (
                            "tblPr".to_owned(),
                            Any::from_json(
                                r#"{"width":5000,"widthType":"pct","bidi":true}"#,
                            )
                            .unwrap(),
                        ),
                        (
                            "grid".to_owned(),
                            Any::from_json("[1200,2400]").unwrap(),
                        ),
                        (
                            "rows".to_owned(),
                            Any::from_json(
                                r#"[{"trPr":{"isHeader":false},"cells":[{"tcPr":{"colspan":1,"rowspan":1,"noWrap":false},"story":"volatile:cell"}]}]"#,
                            )
                            .unwrap(),
                        ),
                    ],
                    attrs: Attrs::new(),
                },
            ],
            &direct(),
        )
        .unwrap();

        let items = project_story(&doc, "body").unwrap();
        const EXPECTED: &str = concat!(
            "canonical-stream-v1\n",
            "{\"Table\":{\"grid\":[1200,2400],\"rows\":[{\"cells\":[{\"tcPr\":{\"colspan\":1,\"noWrap\":false,\"rowspan\":1}}],\"trPr\":{\"isHeader\":false}}],\"tblPr\":{\"bidi\":true,\"width\":5000,\"widthType\":\"pct\"}}}\n",
        );
        assert_eq!(to_canonical_bytes(&items), EXPECTED.as_bytes());
        assert!(!EXPECTED.contains("volatile:cell"));
    }

    #[test]
    fn block_sdt_projects_authored_properties_but_not_child_story_identity() {
        let doc = EditingDoc::new(43);
        doc.create_story("body", "", "Normal", "left").unwrap();
        doc.apply_raw_ops(
            "body",
            vec![
                RawOp::Delete { index: 0, len: 1 },
                RawOp::InsertEmbed {
                    index: 0,
                    kind: "blockSdt".to_owned(),
                    payload: vec![
                        ("story".to_owned(), Any::from("body:sdt0")),
                        ("sdtType".to_owned(), Any::from("richText")),
                        ("tag".to_owned(), Any::from("intro")),
                    ],
                    attrs: Attrs::new(),
                },
            ],
            &direct(),
        )
        .unwrap();

        const EXPECTED: &str = concat!(
            "canonical-stream-v1\n",
            "{\"Embed\":{\"kind\":\"blockSdt\",\"payload\":{\"sdtType\":\"richText\",\"tag\":\"intro\"}}}\n",
        );
        assert_eq!(
            to_canonical_bytes(&project_story(&doc, "body").unwrap()),
            EXPECTED.as_bytes()
        );
        assert!(!EXPECTED.contains("body:sdt0"));
    }

    #[test]
    fn note_ref_embed_matches_canonical_golden() {
        let doc = EditingDoc::new(42);
        doc.create_story("body", "", "Normal", "left").unwrap();
        doc.apply_raw_ops(
            "body",
            vec![
                RawOp::Delete { index: 0, len: 1 },
                RawOp::InsertEmbed {
                    index: 0,
                    kind: "noteRef".to_owned(),
                    payload: vec![("footnoteRefId".to_owned(), Any::Number(5.0))],
                    attrs: Attrs::new(),
                },
            ],
            &direct(),
        )
        .unwrap();

        const EXPECTED: &str = concat!(
            "canonical-stream-v1\n",
            "{\"Embed\":{\"kind\":\"noteRef\",\"payload\":{\"footnoteRefId\":5}}}\n",
        );
        assert_eq!(
            to_canonical_bytes(&project_story(&doc, "body").unwrap()),
            EXPECTED.as_bytes()
        );
    }

    #[test]
    fn representative_story_matches_canonical_stream_v1_golden() {
        let doc = EditingDoc::new(41);
        doc.create_story("body", "A😀 beta", "Normal", "left")
            .unwrap();
        doc.insert_text(
            &direct(),
            Position::new("body", 4),
            "\té",
            FormatPolicy::Plain,
        )
        .unwrap();
        let split = doc
            .split_paragraph(&direct(), Position::new("body", 7), None)
            .unwrap();

        doc.toggle_format(&direct(), StoryRange::new("body", 0, 3), SimpleFormat::Bold)
            .unwrap();
        doc.format_range(
            &direct(),
            StoryRange::new("body", 5, 7),
            &InlineFormatDelta {
                italic: Patch::Set(true),
                color: Patch::Set(ColorPatch::Rgb("112233".to_owned())),
                ..InlineFormatDelta::default()
            },
        )
        .unwrap();
        doc.set_paragraph_attr(&split.first_para_id, "alignment", Any::from("center"))
            .unwrap();
        doc.set_paragraph_attr(&split.first_para_id, "keepNext", Any::Bool(true))
            .unwrap();
        doc.set_paragraph_attr(
            &split.first_para_id,
            "spacingExplicit",
            Any::Map(Arc::new(HashMap::from([
                ("before".to_owned(), Any::Bool(true)),
                ("after".to_owned(), Any::Null),
            ]))),
        )
        .unwrap();
        doc.set_paragraph_attr(&split.second_para_id, "pStyle", Any::from("Heading1"))
            .unwrap();
        doc.insert_hard_break(&direct(), Position::new("body", 9))
            .unwrap();

        let items = project_story(&doc, "body").unwrap();
        const EXPECTED: &str = concat!(
            "canonical-stream-v1\n",
            "{\"CharItem\":{\"ch\":\"A\",\"marks\":{\"bold\":true}}}\n",
            "{\"CharItem\":{\"ch\":\"😀\",\"marks\":{\"bold\":true}}}\n",
            "{\"CharItem\":{\"ch\":\" \",\"marks\":{}}}\n",
            "{\"CharItem\":{\"ch\":\"\\t\",\"marks\":{}}}\n",
            "{\"CharItem\":{\"ch\":\"é\",\"marks\":{\"italic\":true,\"textColor\":{\"rgb\":\"112233\"}}}}\n",
            "{\"CharItem\":{\"ch\":\"b\",\"marks\":{\"italic\":true,\"textColor\":{\"rgb\":\"112233\"}}}}\n",
            "{\"ParaMark\":{\"ppr\":{\"alignment\":\"center\",\"keepNext\":true,\"pStyle\":\"Normal\",\"spacingExplicit\":{\"before\":true}}}}\n",
            "{\"CharItem\":{\"ch\":\"e\",\"marks\":{}}}\n",
            "{\"Embed\":{\"kind\":\"break\",\"payload\":{}}}\n",
            "{\"CharItem\":{\"ch\":\"t\",\"marks\":{}}}\n",
            "{\"CharItem\":{\"ch\":\"a\",\"marks\":{}}}\n",
            "{\"ParaMark\":{\"ppr\":{\"alignment\":\"left\",\"pStyle\":\"Heading1\"}}}\n",
        );
        assert_eq!(to_canonical_bytes(&items), EXPECTED.as_bytes());
        assert_eq!(checksum(&items), 17_861_917_747_005_997_278);
        assert_eq!(
            story_checksum(&doc, "body").unwrap(),
            17_861_917_747_005_997_278
        );
    }

    #[test]
    fn section_break_paragraph_projects_sect_pr_in_para_mark() {
        let doc = EditingDoc::new(51);
        let para = doc.create_story("body", "end", "Normal", "left").unwrap();
        doc.set_paragraph_attr(&para, "sectionBreakType", Any::from("nextPage"))
            .unwrap();
        // Big integers serialize without fractional bytes.
        doc.set_paragraph_attr(
            &para,
            "sectPr",
            Any::Map(Arc::new(HashMap::from([
                ("sectionStart".to_owned(), Any::from("nextPage")),
                ("pageWidth".to_owned(), Any::BigInt(15840)),
                ("pageHeight".to_owned(), Any::BigInt(12240)),
                ("orientation".to_owned(), Any::from("landscape")),
                ("marginTop".to_owned(), Any::BigInt(720)),
                ("columnCount".to_owned(), Any::BigInt(2)),
                ("separator".to_owned(), Any::Bool(true)),
                ("headerDistance".to_owned(), Any::Null),
            ]))),
        )
        .unwrap();

        let items = project_story(&doc, "body").unwrap();
        const EXPECTED: &str = concat!(
            "canonical-stream-v1\n",
            "{\"CharItem\":{\"ch\":\"e\",\"marks\":{}}}\n",
            "{\"CharItem\":{\"ch\":\"n\",\"marks\":{}}}\n",
            "{\"CharItem\":{\"ch\":\"d\",\"marks\":{}}}\n",
            "{\"ParaMark\":{\"ppr\":{\"alignment\":\"left\",\"pStyle\":\"Normal\",\"sectPr\":{\"columnCount\":2,\"marginTop\":720,\"orientation\":\"landscape\",\"pageHeight\":12240,\"pageWidth\":15840,\"sectionStart\":\"nextPage\",\"separator\":true},\"sectionBreakType\":\"nextPage\"}}}\n",
        );
        assert_eq!(to_canonical_bytes(&items), EXPECTED.as_bytes());
    }

    #[test]
    fn paragraph_id_churn_does_not_change_stream_or_checksum() {
        let direct_doc = EditingDoc::new(101);
        direct_doc
            .create_story("body", "stable", "Normal", "left")
            .unwrap();

        let churned_doc = EditingDoc::new(202);
        churned_doc
            .create_story("body", "stable", "Normal", "left")
            .unwrap();
        let split = churned_doc
            .split_paragraph(&direct(), Position::new("body", 3), None)
            .unwrap();
        churned_doc
            .merge_paragraphs(&direct(), &split.first_para_id, MergeDirection::Forward)
            .unwrap();

        let direct_items = project_story(&direct_doc, "body").unwrap();
        let churned_items = project_story(&churned_doc, "body").unwrap();
        assert_ne!(
            direct_doc.paragraphs("body").unwrap()[0].para_id,
            churned_doc.paragraphs("body").unwrap()[0].para_id
        );
        assert_eq!(direct_items, churned_items);
        assert_eq!(checksum(&direct_items), checksum(&churned_items));
        assert_eq!(
            story_checksum(&direct_doc, "body").unwrap(),
            story_checksum(&churned_doc, "body").unwrap()
        );
    }

    #[test]
    fn commented_story_matches_the_commentids_golden() {
        let doc = EditingDoc::new(51);
        doc.create_story("body", "abcde", "Normal", "left").unwrap();
        let ctx = EditCtx::local(String::new(), String::new());
        // Keys are deliberately out of positional order: ordinals must come from
        // covered-unit order, not from the volatile comment ids.
        doc.apply_raw_ops(
            "body",
            vec![
                RawOp::SetComment {
                    id: "7".to_owned(),
                    ranges: vec![(1, 4)],
                    author: String::new(),
                    date: String::new(),
                    body: Any::Null,
                },
                RawOp::SetComment {
                    id: "3".to_owned(),
                    ranges: vec![(3, 5)],
                    author: String::new(),
                    date: String::new(),
                    body: Any::Null,
                },
            ],
            &ctx,
        )
        .unwrap();

        let items = project_story(&doc, "body").unwrap();
        const EXPECTED: &str = concat!(
            "canonical-stream-v1\n",
            "{\"CharItem\":{\"ch\":\"a\",\"marks\":{}}}\n",
            "{\"CharItem\":{\"ch\":\"b\",\"commentIds\":[0],\"marks\":{}}}\n",
            "{\"CharItem\":{\"ch\":\"c\",\"commentIds\":[0],\"marks\":{}}}\n",
            "{\"CharItem\":{\"ch\":\"d\",\"commentIds\":[0,1],\"marks\":{}}}\n",
            "{\"CharItem\":{\"ch\":\"e\",\"commentIds\":[1],\"marks\":{}}}\n",
            "{\"ParaMark\":{\"ppr\":{\"alignment\":\"left\",\"pStyle\":\"Normal\"}}}\n",
        );
        assert_eq!(to_canonical_bytes(&items), EXPECTED.as_bytes());
        assert_eq!(checksum(&items), 18_396_494_270_826_384_770);
        assert_eq!(
            story_checksum(&doc, "body").unwrap(),
            18_396_494_270_826_384_770
        );
    }

    #[test]
    fn comment_id_churn_does_not_change_stream_or_checksum() {
        let ctx = EditCtx::local(String::new(), String::new());
        let raw_keyed = EditingDoc::new(61);
        raw_keyed
            .create_story("body", "hello", "Normal", "left")
            .unwrap();
        raw_keyed
            .apply_raw_ops(
                "body",
                vec![RawOp::SetComment {
                    id: "42".to_owned(),
                    ranges: vec![(0, 5)],
                    author: "Ada".to_owned(),
                    date: DATE.to_owned(),
                    body: Any::from("side-map body"),
                }],
                &ctx,
            )
            .unwrap();

        // Same coverage authored through the typed op with a generated
        // `{client}:{counter}` key and different metadata.
        let typed = EditingDoc::new(62);
        typed
            .create_story("body", "hello", "Normal", "left")
            .unwrap();
        typed
            .add_comment(
                &[StoryRange::new("body", 0, 5)],
                "Grace",
                DATE,
                Any::from("other body"),
            )
            .unwrap();

        assert_eq!(
            project_story(&raw_keyed, "body").unwrap(),
            project_story(&typed, "body").unwrap()
        );
        assert_eq!(
            story_checksum(&raw_keyed, "body").unwrap(),
            story_checksum(&typed, "body").unwrap()
        );
        // And commenting changed the stream relative to the uncommented story.
        let plain = EditingDoc::new(63);
        plain
            .create_story("body", "hello", "Normal", "left")
            .unwrap();
        assert_ne!(
            story_checksum(&plain, "body").unwrap(),
            story_checksum(&typed, "body").unwrap()
        );
    }

    #[test]
    fn unresolvable_and_empty_comment_anchors_are_skipped() {
        let doc = EditingDoc::new(71);
        doc.create_story("body", "xy", "Normal", "left").unwrap();
        let ctx = EditCtx::local(String::new(), String::new());
        doc.apply_raw_ops(
            "body",
            vec![RawOp::SetComment {
                id: "5".to_owned(),
                ranges: vec![(0, 2)],
                author: String::new(),
                date: String::new(),
                body: Any::Null,
            }],
            &ctx,
        )
        .unwrap();
        let commented = story_checksum(&doc, "body").unwrap();

        // Deleting every covered unit collapses the anchors to an empty interval;
        // the projection must then match a never-commented equivalent document.
        doc.apply_raw_ops("body", vec![RawOp::Delete { index: 0, len: 2 }], &ctx)
            .unwrap();
        let plain = EditingDoc::new(72);
        plain.create_story("body", "", "Normal", "left").unwrap();
        assert_ne!(commented, story_checksum(&doc, "body").unwrap());
        assert_eq!(
            story_checksum(&doc, "body").unwrap(),
            story_checksum(&plain, "body").unwrap()
        );
    }

    #[test]
    fn checksum_changes_with_character_marks_and_paragraph_properties() {
        let base = EditingDoc::new(301);
        base.create_story("body", "abc", "Normal", "left").unwrap();
        let marked = EditingDoc::new(302);
        marked
            .create_story("body", "abc", "Normal", "left")
            .unwrap();
        marked
            .toggle_format(&direct(), StoryRange::new("body", 0, 1), SimpleFormat::Bold)
            .unwrap();
        let changed_ppr = EditingDoc::new(303);
        let changed_para = changed_ppr
            .create_story("body", "abc", "Normal", "left")
            .unwrap();
        changed_ppr
            .set_paragraph_attr(&changed_para, "alignment", Any::from("right"))
            .unwrap();

        let base_checksum = story_checksum(&base, "body").unwrap();
        assert_ne!(base_checksum, story_checksum(&marked, "body").unwrap());
        assert_ne!(base_checksum, story_checksum(&changed_ppr, "body").unwrap());
    }
}
