//! Aggregated read-state queries for host UI surfaces.

use std::collections::{BTreeMap, BTreeSet, HashSet};
use std::sync::Arc;

use serde_json::Value;
use yrs::{Any, Map, MapRef, Out, ReadTxn, TextRef, Transact};

use crate::format::run_font_slot_flags;
use crate::inline_content::{field_words, node_words, revision_text};
use crate::op::{OpError, OpResult};
use crate::ops::{Chunk, ChunkKind, capture_pilcrow};
use crate::queries::{OMML, TextView};
use crate::{
    ChangeInfo, EditingDoc, KIND_KEY, ParagraphId, StoryId, StoryRange, map_string, story_ref,
};

/// Preview cap for [`RevisionInfo::preview`], in Unicode scalar values.
const PREVIEW_MAX_CHARS: usize = 80;

/// What a list of changes says for a chunk in other words than those of the text.
enum Words {
    Control(Any),
    Equation(String),
    Field,
    /// A field whose links and simple fields stand before it.
    Whole,
    /// What stands at this place of the result of the next [`Words::Whole`]; negative for what
    /// stands in its instruction.
    Part(i64),
}

/// The chunks of a change that are worded otherwise, in order.
fn worded<'a, T: ReadTxn>(chunks: &'a [Chunk], txn: &T) -> Vec<(&'a Chunk, Words)> {
    // The parts of a field stand right before it, and the marks begin anew in every paragraph.
    let mut field = None;
    let mut worded = Vec::new();
    for chunk in chunks.iter().rev() {
        let mark = chunk.attrs.get("fieldResult");
        let index = projection_number(mark, "index");
        let held = field.is_some() && projection_number(mark, "id") == field;
        let own = match &chunk.kind {
            ChunkKind::Pilcrow(_) => {
                field = None;
                None
            }
            ChunkKind::Embed(Some(map)) => match map_string(map, txn, KIND_KEY).as_deref() {
                Some("sdt") => match map.get(txn, "content") {
                    Some(Out::Any(content)) => Some(Words::Control(content)),
                    _ => None,
                },
                Some("math") => map_string(map, txn, OMML).map(Words::Equation),
                Some("field") => match projection_id(map, txn) {
                    Some(id) => {
                        field = Some(id);
                        Some(Words::Whole)
                    }
                    None => Some(Words::Field),
                },
                _ => None,
            },
            _ => None,
        };
        let words = match (own, index) {
            (None | Some(Words::Field), Some(index)) if held => Some(Words::Part(index)),
            // What stands in an instruction is no text, also where its field is not in the change.
            (Some(Words::Field), Some(..0)) => None,
            (own, _) => own,
        };
        worded.extend(words.map(|words| (chunk, words)));
    }
    worded.reverse();
    worded
}

/// The mark that a field shares with the links and simple fields of its result that stand
/// before it. The label of a contents line stands before its field in order as it is.
fn projection_id<T: ReadTxn>(field: &MapRef, txn: &T) -> Option<i64> {
    let Some(Out::Any(projection)) = field.get(txn, "resultProjection") else {
        return None;
    };
    let label = map_string(field, txn, "spanningFieldProjection");
    projection_number(Some(&projection), "id").filter(|_| label.as_deref() != Some("unlinkedToc"))
}

fn projection_number(mark: Option<&Any>, key: &str) -> Option<i64> {
    match mark {
        Some(Any::Map(mark)) => {
            crate::bridge::any_number(mark.get(key)?).map(|number| number as i64)
        }
        _ => None,
    }
}

/// The text a field shows, without the links and simple fields that stand before it.
fn field_display<T: ReadTxn>(chunk: &Chunk, txn: &T) -> Option<Any> {
    match &chunk.kind {
        ChunkKind::Embed(Some(map)) => match map.get(txn, "displayText")? {
            Out::Any(words) => Some(words),
            _ => None,
        },
        _ => None,
    }
}

/// What a field shows with its `parts` in their places in its result.
fn whole_words<T: ReadTxn>(
    chunk: &Chunk,
    parts: &[(i64, String)],
    txn: &T,
    depth: usize,
) -> String {
    let display = match field_display(chunk, txn) {
        Some(Any::String(display)) => display,
        _ => "".into(),
    };
    let shown = || parts.iter().filter(|(at, _)| *at >= 0);
    let plain = |text: &str| text.replace(['\t', '\n'], "");
    let model = match &chunk.kind {
        ChunkKind::Embed(Some(map)) => map_string(map, txn, "fieldData"),
        _ => None,
    }
    .and_then(|data| docx_parse::json::reparse_scanned_model::<Value>(&data, depth).ok());
    let result = model.as_ref().and_then(|model| {
        model["structuredResult"]["inline"]
            .as_array()
            .or_else(|| model["fieldResult"].as_array())
    });
    // The order is right where its own words are those that the field shows, which knows what a
    // style hides: with the fields nested in it, or without them.
    for nested in [true, false] {
        let (mut text, mut own) = (String::new(), String::new());
        let mut parts = shown().peekable();
        for (index, node) in result.into_iter().flatten().enumerate() {
            while let Some((_, part)) = parts.next_if(|(at, _)| *at <= index as i64) {
                text.push_str(part);
            }
            let kind = node["type"].as_str();
            if matches!(kind, Some("hyperlink" | "simpleField"))
                || (!nested && kind == Some("complexField"))
            {
                continue;
            }
            let mut words = String::new();
            node_words(node, false, &mut words);
            own.push_str(&words);
            if kind != Some("run") || node["formatting"]["hidden"] != true {
                text.push_str(&words);
            }
        }
        if plain(&own) == plain(&display) {
            text.extend(parts.map(|(_, part)| part.as_str()));
            return text;
        }
    }
    shown()
        .map(|(_, part)| part.as_str())
        .chain([&*display])
        .collect()
}

/// One toggle mark aggregated over a range: active on every text unit
/// ([`TriState::On`]), on none ([`TriState::Off`]), or on some ([`TriState::Mixed`]).
/// A range without any text unit reports [`TriState::Off`].
#[derive(Clone, Copy, Debug, Eq, PartialEq)]
pub enum TriState {
    On,
    Off,
    Mixed,
}

impl TriState {
    fn fold(current: Option<TriState>, active: bool) -> Option<TriState> {
        Some(match (current, active) {
            (None | Some(TriState::On), true) => TriState::On,
            (None | Some(TriState::Off), false) => TriState::Off,
            _ => TriState::Mixed,
        })
    }
}

/// Uniform-or-mixed aggregation of one attribute value across text units.
enum ValueAgg<'a> {
    /// No text unit seen yet.
    Empty,
    /// Every text unit so far agrees on this value (`None` = attribute absent).
    Uniform(Option<&'a Any>),
    Mixed,
}

impl<'a> ValueAgg<'a> {
    fn fold(&mut self, value: Option<&'a Any>) {
        // Explicit `Any::Null` is the schema's "attribute removed" marker —
        // normalize it to absent so `bold:null` text and untouched text agree.
        let value = value.filter(|value| **value != Any::Null);
        match self {
            Self::Empty => *self = Self::Uniform(value),
            Self::Uniform(current) if *current == value => {}
            Self::Uniform(_) => *self = Self::Mixed,
            Self::Mixed => {}
        }
    }

    fn uniform(&self) -> Option<&'a Any> {
        match self {
            Self::Uniform(value) => *value,
            _ => None,
        }
    }
}

fn inherits_font_slot(character: char) -> bool {
    // Matches the combining ranges in ooxml_text's font-slot classifier.
    matches!(character as u32,
        0x0300..=0x036f | 0x1ab0..=0x1aff | 0x1dc0..=0x1dff | 0x20d0..=0x20ff | 0xfe20..=0xfe2f
    )
}

fn fold_selection_font<'a>(
    family: &mut ValueAgg<'a>,
    chunk: &'a crate::ops::Chunk,
    from: u32,
    to: u32,
) {
    if matches!(family, ValueAgg::Mixed) {
        return;
    }
    let text = match &chunk.kind {
        ChunkKind::Text(text) => text.as_str(),
        _ => "",
    };
    let fonts = match chunk.attrs.get("fontFamily") {
        Some(Any::Map(fonts)) => Some(fonts),
        _ => None,
    };
    let slot = |key: &str| {
        fonts
            .and_then(|fonts| fonts.get(key))
            .filter(|value| matches!(value, Any::String(_)))
    };
    let latin = slot("ascii").or_else(|| slot("hAnsi"));
    // A theme reference wins over the literal; this read has no resolved layout theme.
    let east_asia = if slot("eastAsiaTheme").is_some() {
        None
    } else {
        slot("eastAsia").or(latin)
    };
    if latin == east_asia {
        family.fold(latin);
        return;
    }
    let (complex_script, hint) = run_font_slot_flags(
        chunk.attrs.get("complexScript"),
        chunk.attrs.get("fontFamily"),
    );
    if complex_script || (!hint && text.is_ascii()) {
        family.fold(latin);
        return;
    }

    let mut offset = chunk.start;
    let Some((mut start, first)) = text.char_indices().find(|&(_, character)| {
        let end = offset + character.len_utf16() as u32;
        if end > from {
            return true;
        }
        offset = end;
        false
    }) else {
        return;
    };
    let mut used = [false; 2];
    if offset < to && inherits_font_slot(first) {
        let base = text[..start]
            .char_indices()
            .rev()
            .find(|&(_, character)| !inherits_font_slot(character))
            .map_or("", |(byte, character)| {
                &text[byte..byte + character.len_utf8()]
            });
        let east_asian_base = ooxml_text::font_slot_characters(base, false, hint)
            .next()
            .is_some_and(|(_, slot)| slot == 2);
        used[usize::from(east_asian_base)] = true;

        let mut characters = text[start..].chars();
        while offset < to {
            let Some(character) = characters.next().filter(|&ch| inherits_font_slot(ch)) else {
                break;
            };
            start += character.len_utf8();
            offset += character.len_utf16() as u32;
        }
    }

    let mut slots = ooxml_text::font_slot_characters(&text[start..], false, hint);
    while offset < to {
        let Some((character, slot)) = slots.next() else {
            break;
        };
        offset += character.len_utf16() as u32;
        used[usize::from(slot == 2)] = true;
        if used[0] && used[1] {
            *family = ValueAgg::Mixed;
            return;
        }
    }
    if used[0] {
        family.fold(latin);
    }
    if used[1] {
        family.fold(east_asia);
    }
}

/// Aggregated selection state over one story range.
#[derive(Clone, Debug, PartialEq)]
pub struct SelectionContextInfo {
    // Tri-state inline marks.
    pub bold: TriState,
    pub italic: TriState,
    pub underline: TriState,
    pub strike: TriState,
    pub superscript: TriState,
    pub subscript: TriState,
    // -- uniform-or-null value marks --
    /// The uniform effective Latin/East Asian family, or `None` when mixed/absent.
    pub font_family: Option<String>,
    /// Uniform font size in half-points, or `None` when mixed or absent.
    pub font_size: Option<f64>,
    /// The uniform text color: the `rgb` hex when set, else the theme color
    /// name; `None` when mixed/absent.
    pub color: Option<String>,
    /// The uniform highlight color name, or `None` when mixed/absent.
    pub highlight: Option<String>,
    // Paragraph state at the range start.
    pub para_id: ParagraphId,
    /// The paragraph's `pStyle`, extracted from `paragraph_properties`.
    pub style_id: Option<String>,
    /// The paragraph's `alignment`, extracted from `paragraph_properties`.
    pub alignment: Option<String>,
    /// The full pilcrow property bag (indent, spacing, `numPr`, and any other
    /// op-set extras) excluding schema identity keys.
    pub paragraph_properties: std::collections::BTreeMap<String, Any>,
    // -- flags --
    /// `start != end`.
    pub has_selection: bool,
    /// The range's ends sit in different paragraphs.
    pub is_multi_paragraph: bool,
    /// The range's story is a table-cell story (referenced from a `table`
    /// embed anywhere in the document).
    pub in_table: bool,
    /// `Some(kind)` when the range covers exactly one non-pilcrow embed unit
    /// (image, drawing, …); the embed's `_kind` discriminator.
    pub embed_kind: Option<String>,
    /// Every aggregated text unit carries a pending `ins` revision.
    pub in_insertion: bool,
    /// Every aggregated text unit carries a pending `del` revision.
    pub in_deletion: bool,
}

#[cfg(test)]
thread_local! {
    /// Stories [`EditingDoc::list_revisions`] read rather than reused.
    static REVISION_LISTS_READ: std::cell::Cell<usize> = const { std::cell::Cell::new(0) };
}

/// The revisions [`EditingDoc::list_revisions`] last listed, which later calls
/// keep for every story not stamped since.
#[derive(Default)]
pub(crate) struct RevisionLists {
    /// The story revision of the last listing; `None` until a listing completes.
    read_at: Option<u64>,
    /// Each live story's revisions as of `read_at`, for the stories that list any.
    listed: BTreeMap<String, Arc<[RevisionInfo]>>,
    /// The stories with changes but without a paragraph: a table alone in its story has its changes
    /// placed in its cells. Each with the stories passed in search of a place, as they hold none.
    elsewhere: BTreeMap<String, BTreeSet<String>>,
}

impl RevisionLists {
    /// Drops every listing, so the next call reads every story.
    pub(crate) fn forget(&mut self) {
        self.read_at = None;
        self.listed.clear();
        self.elsewhere.clear();
    }
}

/// One tracked-change revision entry from [`EditingDoc::list_revisions`].
///
/// Entries mirror [`EditingDoc::list_changes`] (adjacent same-revision runs
/// coalesced, ordered by position within each story); a revision whose runs
/// are non-adjacent yields one entry per run.
#[derive(Clone, Debug, PartialEq)]
pub struct RevisionInfo {
    pub story: StoryId,
    pub change: ChangeInfo,
    /// The raw text under the change's range (deleted text included), with the
    /// words each field shows, capped at `PREVIEW_MAX_CHARS` characters. Empty
    /// for paragraph-mark revisions.
    pub preview: String,
}

/// Collects every story id referenced as a cell story by a `table` embed
/// (payload `rows[*].cells[*].story`). Nested tables are covered because a
/// nested table's embed lives in a cell story that is itself iterated.
pub(crate) fn table_cell_stories<T: ReadTxn>(doc: &EditingDoc, txn: &T) -> HashSet<String> {
    let mut cells = HashSet::new();
    let Some(stories) = txn.get_map(crate::STORIES) else {
        return cells;
    };
    for (story_id, value) in crate::live_stories(&stories, txn) {
        #[cfg(test)]
        crate::TABLE_MEMBERSHIP_STORIES_SCANNED.with(|scanned| scanned.set(scanned.get() + 1));
        let Out::YText(story) = value else {
            continue;
        };
        collect_table_cell_stories(doc, txn, story_id, &story, &mut cells);
    }
    cells
}

pub(crate) fn is_table_cell_story<T: ReadTxn>(doc: &EditingDoc, txn: &T, story: &str) -> bool {
    let epoch = doc.committed_epoch();
    let structure = doc.story_revisions.lock().unwrap().structure;
    let mut membership = doc.table_membership.lock().unwrap();
    if membership
        .as_ref()
        .is_none_or(|cached| cached.structure != structure)
    {
        *membership = Some(crate::TableMembership {
            epoch,
            structure,
            cells: table_cell_stories(doc, txn),
        });
    }
    let membership = membership.as_mut().unwrap();
    membership.epoch = epoch;
    membership.cells.contains(story)
}

fn collect_table_cell_stories<T: ReadTxn>(
    doc: &EditingDoc,
    txn: &T,
    story_id: &str,
    story: &TextRef,
    cells: &mut HashSet<String>,
) {
    for chunk in doc.chunk_snapshot(story_id, story, txn).iter() {
        let ChunkKind::Embed(Some(map)) = &chunk.kind else {
            continue;
        };
        if map_string(map, txn, KIND_KEY).as_deref() != Some("table") {
            continue;
        }
        let Some(Out::Any(Any::Array(rows))) = map.get(txn, "rows") else {
            continue;
        };
        for row in rows.iter() {
            let Any::Map(row) = row else {
                continue;
            };
            let Some(Any::Array(row_cells)) = row.get("cells") else {
                continue;
            };
            for cell in row_cells.iter() {
                let Any::Map(cell) = cell else {
                    continue;
                };
                if let Some(Any::String(story_id)) = cell.get("story") {
                    cells.insert(story_id.to_string());
                }
            }
        }
    }
}

impl EditingDoc {
    /// Aggregates text-unit marks and start-paragraph state over a story range.
    pub fn selection_context(&self, range: &StoryRange) -> OpResult<SelectionContextInfo> {
        if range.end < range.start {
            return Err(OpError::InvalidRange {
                start: range.start,
                end: range.end,
            });
        }
        let txn = self.yrs_doc().transact();
        let story = match story_ref(&txn, &range.story) {
            Ok(story) => story,
            Err(crate::EditError::CellHasNoStory(_)) => {
                let cell = crate::empty_cells::EmptyCell::new(&range.story);
                let mut info = cell.doc().selection_context(range)?;
                info.in_table = true;
                return Ok(info);
            }
            Err(error) => return Err(error.into()),
        };
        let story_len = yrs::Text::len(&story, &txn);
        if range.end > story_len {
            return Err(OpError::OutOfBounds {
                index: range.end,
                len: story_len,
            });
        }

        let bounds = self.paragraph_index(&range.story)?;
        let start_para = bounds
            .para_at(range.start)
            .ok_or_else(|| OpError::UnknownStory(range.story.clone()))?;
        let end_para = bounds
            .para_at(range.end.min(story_len.saturating_sub(1)))
            .ok_or_else(|| OpError::UnknownStory(range.story.clone()))?;
        let is_multi_paragraph = start_para.para_id != end_para.para_id;
        let segments = self.segment_index(&range.story)?;
        let units = segments.segment_units().expect("formatted index built");
        let (first, last) = bounds.unit_range(range.start, range.end);
        let mut chunks = Vec::new();
        for (unit, segments) in units.iter().enumerate().take(last + 1).skip(first) {
            let mut offset = bounds.unit_start(unit).expect("paragraph unit");
            for (insert, attributes) in segments.iter() {
                let chunk = crate::ops::chunk_at(insert, attributes.as_deref(), offset, &txn);
                offset += chunk.len;
                chunks.push(chunk);
            }
        }

        // Paragraph properties from the start paragraph's pilcrow map.
        let (para_id, para_props) = chunks
            .iter()
            .find_map(|chunk| match &chunk.kind {
                ChunkKind::Pilcrow(map) if chunk.start == start_para.pilcrow => {
                    Some(capture_pilcrow(map, &txn))
                }
                _ => None,
            })
            .ok_or_else(|| OpError::ExpectedPilcrow {
                story: range.story.clone(),
                index: start_para.pilcrow,
            })?;
        let paragraph_properties: std::collections::BTreeMap<String, Any> = para_props
            .into_iter()
            .filter(|(key, _)| !crate::is_identity_key(key))
            .collect();
        let prop_string = |key: &str| match paragraph_properties.get(key) {
            Some(Any::String(value)) => Some(value.to_string()),
            _ => None,
        };

        let is_text_unit = |index: u32| {
            chunks
                .iter()
                .find(|chunk| chunk.start <= index && index < chunk.end())
                .is_some_and(|chunk| chunk.is_run_text(&txn))
        };

        // The effective mark range: the range itself, or the caret-adjacent
        // text unit (before within the paragraph, else after).
        let (mark_from, mark_to) = if range.start == range.end {
            let at = range.start;
            if at > start_para.start && is_text_unit(at - 1) {
                (at - 1, at)
            } else if at < start_para.pilcrow && is_text_unit(at) {
                (at, at + 1)
            } else {
                (at, at)
            }
        } else {
            (range.start, range.end)
        };

        let mut bold = None;
        let mut italic = None;
        let mut underline = None;
        let mut strike = None;
        let mut superscript = None;
        let mut subscript = None;
        let mut ins = None;
        let mut del = None;
        let mut font_family = ValueAgg::Empty;
        let mut font_size = ValueAgg::Empty;
        let mut color = ValueAgg::Empty;
        let mut highlight = ValueAgg::Empty;
        for chunk in chunks.iter() {
            if chunk.start >= mark_to {
                break;
            }
            if chunk.end() <= mark_from || !chunk.is_run_text(&txn) {
                continue;
            }
            bold = TriState::fold(bold, chunk.attr_active("bold"));
            italic = TriState::fold(italic, chunk.attr_active("italic"));
            underline = TriState::fold(underline, chunk.attr_active("underline"));
            strike = TriState::fold(strike, chunk.attr_active("strike"));
            superscript = TriState::fold(superscript, chunk.attr_active("superscript"));
            subscript = TriState::fold(subscript, chunk.attr_active("subscript"));
            ins = TriState::fold(ins, chunk.attr_active(crate::INS));
            del = TriState::fold(del, chunk.attr_active(crate::DEL));
            fold_selection_font(&mut font_family, chunk, mark_from, mark_to);
            font_size.fold(chunk.attrs.get("fontSize"));
            color.fold(chunk.attrs.get("textColor"));
            highlight.fold(chunk.attrs.get("highlight"));
        }

        let map_field = |value: Option<&Any>, key: &str| match value {
            Some(Any::Map(map)) => map.get(key).cloned(),
            _ => None,
        };
        let font_family = match font_family.uniform() {
            Some(Any::String(family)) => Some(family.to_string()),
            _ => None,
        };
        let font_size = match (
            map_field(font_size.uniform(), "size"),
            map_field(font_size.uniform(), "sizeCs"),
        ) {
            // Font size remains in half-points.
            (Some(Any::Number(half_points)), _) => Some(half_points),
            (_, Some(Any::Number(half_points_cs))) => Some(half_points_cs),
            _ => None,
        };
        let color = match (
            map_field(color.uniform(), "rgb"),
            map_field(color.uniform(), "themeColor"),
        ) {
            (Some(Any::String(rgb)), _) => Some(rgb.to_string()),
            (_, Some(Any::String(theme))) => Some(theme.to_string()),
            _ => None,
        };
        let highlight = match map_field(highlight.uniform(), "color") {
            Some(Any::String(name)) => Some(name.to_string()),
            _ => None,
        };

        let embed_kind = if range.end == range.start + 1 {
            chunks
                .iter()
                .find(|chunk| chunk.start <= range.start && range.start < chunk.end())
                .and_then(|chunk| match &chunk.kind {
                    ChunkKind::Embed(Some(map)) => {
                        Some(map_string(map, &txn, KIND_KEY).unwrap_or_default())
                    }
                    ChunkKind::Embed(None) => Some(String::new()),
                    _ => None,
                })
        } else {
            None
        };

        Ok(SelectionContextInfo {
            bold: bold.unwrap_or(TriState::Off),
            italic: italic.unwrap_or(TriState::Off),
            underline: underline.unwrap_or(TriState::Off),
            strike: strike.unwrap_or(TriState::Off),
            superscript: superscript.unwrap_or(TriState::Off),
            subscript: subscript.unwrap_or(TriState::Off),
            font_family,
            font_size,
            color,
            highlight,
            para_id,
            style_id: prop_string("pStyle"),
            alignment: prop_string("alignment"),
            paragraph_properties,
            has_selection: range.start != range.end,
            is_multi_paragraph,
            in_table: is_table_cell_story(self, &txn, &range.story),
            embed_kind,
            in_insertion: ins == Some(TriState::On),
            in_deletion: del == Some(TriState::On),
        })
    }

    /// Enumerates every tracked-change revision in the document, across all
    /// stories in sorted story-id order (see [`RevisionInfo`]).
    pub fn list_revisions(&self) -> OpResult<Vec<RevisionInfo>> {
        let mut lists = self.revision_lists.lock().unwrap();
        let misplaced = self.misplaced_revisions(&lists);
        // The stories to read, named under one transaction: a story stamped after
        // it is read again by the next call.
        let (revision, stale) = {
            let txn = self.yrs_doc().transact();
            let Some(stories) = txn.get_map(crate::STORIES) else {
                lists.forget();
                return Ok(Vec::new());
            };
            match lists.read_at {
                Some(read_at) => {
                    let (revision, changed) = self.stories_changed_since(read_at);
                    // Plain text typed into a story that lists nothing adds nothing.
                    let marked = self.stories_marked_since(read_at);
                    let changed: Vec<String> = changed
                        .into_iter()
                        .filter(|id| {
                            lists.listed.contains_key(id)
                                || lists.elsewhere.contains_key(id)
                                || marked.contains(id)
                        })
                        .chain(misplaced)
                        .collect();
                    let removed = txn.get_map(crate::REMOVED_STORIES);
                    let live = |id: &str| {
                        stories.contains_key(&txn, id)
                            && !removed
                                .as_ref()
                                .is_some_and(|removed| removed.contains_key(&txn, id))
                    };
                    for id in &changed {
                        lists.listed.remove(id);
                        lists.elsewhere.remove(id);
                    }
                    let stale: Vec<String> = changed.into_iter().filter(|id| live(id)).collect();
                    (revision, stale)
                }
                None => {
                    lists.forget();
                    let revision = self.story_revisions.lock().unwrap().current;
                    let stale = crate::live_stories(&stories, &txn)
                        .map(|(id, _)| id.to_owned())
                        .collect();
                    (revision, stale)
                }
            }
        };
        for story_id in stale {
            let (listed, passed) = match self.story_revision_list(&story_id) {
                Ok(listed) => listed,
                Err(error) => {
                    lists.forget();
                    return Err(error);
                }
            };
            if let Some(passed) = passed {
                lists.elsewhere.insert(story_id.clone(), passed);
            }
            if !listed.is_empty() {
                lists.listed.insert(story_id, Arc::from(listed));
            }
        }
        lists.read_at = Some(revision);
        Ok(lists
            .listed
            .values()
            .flat_map(|listed| listed.iter().cloned())
            .collect())
    }

    /// The stories of [`RevisionLists::elsewhere`] that did not change themselves, but where a
    /// place is no longer the first paragraph of its story or a story passed over did change.
    fn misplaced_revisions(&self, lists: &RevisionLists) -> Vec<String> {
        let Some(read_at) = lists.read_at.filter(|_| !lists.elsewhere.is_empty()) else {
            return Vec::new();
        };
        let (_, changed) = self.stories_changed_since(read_at);
        if changed.is_empty() {
            return Vec::new();
        }
        let has_changed = |story: &str| {
            let found = changed.binary_search_by(|changed| changed.as_str().cmp(story));
            found.is_ok()
        };
        let txn = self.yrs_doc().transact();
        let leads = |place: &crate::op::Loc| {
            crate::story_text(&txn, &place.story).is_some_and(|story| {
                let bounds = crate::op::para_bounds(&story, &txn);
                bounds
                    .first()
                    .is_some_and(|first| first.para_id == place.para)
            })
        };
        let mut misplaced = Vec::new();
        for (id, passed) in &lists.elsewhere {
            let listed = lists.listed.get(id).map_or(&[][..], |listed| &listed[..]);
            let mut places = listed.iter().map(|revision| &revision.change.range.start);
            if !has_changed(id)
                && (passed.iter().any(|story| has_changed(story))
                    || places.any(|place| has_changed(&place.story) && !leads(place)))
            {
                misplaced.push(id.clone());
            }
        }
        misplaced
    }

    /// [`Self::list_revisions`]' entries for one story.
    fn story_revision_list(
        &self,
        story_id: &str,
    ) -> OpResult<(Vec<RevisionInfo>, Option<BTreeSet<String>>)> {
        #[cfg(test)]
        REVISION_LISTS_READ.with(|read| read.set(read.get() + 1));
        let mut result = Vec::new();
        let (changes, passed) = self.placed_changes(story_id)?;
        {
            if changes.is_empty() {
                return Ok((result, passed));
            }
            let txn = self.yrs_doc().transact();
            let story = crate::story_ref(&txn, story_id)?;
            let bounds = crate::op::para_bounds(&story, &txn);
            let chunks = self.chunk_snapshot(story_id, &story, &txn);
            let views = crate::queries::para_views(&txn, TextView::Raw, &chunks);
            for (change, _) in changes {
                let preview = if matches!(
                    change.kind,
                    crate::ChangeKind::ParagraphMarkInsertion
                        | crate::ChangeKind::ParagraphMarkDeletion
                        | crate::ChangeKind::ParagraphPropertiesChanged
                        | crate::ChangeKind::TableRowInsertion
                        | crate::ChangeKind::TableRowDeletion
                        | crate::ChangeKind::TableInsertion
                        | crate::ChangeKind::TableDeletion
                ) || bounds.is_empty()
                {
                    String::new()
                } else {
                    let from = crate::op::global_in_bounds(&bounds, &change.range.start)?;
                    let to = crate::op::global_in_bounds(&bounds, &change.range.end)?;
                    if to < from {
                        return Err(OpError::InvalidRange {
                            start: from,
                            end: to,
                        });
                    }
                    let views = &views[views.partition_point(|para| para.pilcrow < from)
                        ..views.partition_point(|para| para.raw_start < to)];
                    let mut full = String::new();
                    let mut parts: Vec<(i64, String)> = Vec::new();
                    let mut start = from;
                    let held = &chunks[chunks.partition_point(|chunk| chunk.end() <= from)
                        ..chunks.partition_point(|chunk| chunk.start < to)];
                    for (chunk, words) in &worded(held, &txn) {
                        if full.len() > 4 * PREVIEW_MAX_CHARS {
                            break;
                        }
                        if start < chunk.start {
                            for para in views {
                                para.view_slice_of_raw(start, chunk.start, &mut full);
                            }
                        }
                        let from = start.max(chunk.start);
                        start = to.min(chunk.end());
                        let content = match words {
                            Words::Control(content) => content,
                            Words::Equation(omml) => {
                                let changes = docx_parse::equation_changes::listed(omml);
                                let mut changes = changes.into_iter();
                                let own = changes.find(|own| own.ids.contains(&change.revision_id));
                                // A change around the equation has all its letters.
                                let words = match (own, &chunk.kind) {
                                    (Some(own), _) => own.words,
                                    (None, ChunkKind::Embed(Some(map))) => {
                                        map_string(map, &txn, "plainText").unwrap_or_default()
                                    }
                                    _ => String::new(),
                                };
                                full.push_str(field_words(Some(&Any::from(words))));
                                continue;
                            }
                            Words::Field => {
                                full.push_str(field_words(field_display(chunk, &txn).as_ref()));
                                continue;
                            }
                            Words::Part(index) => {
                                let mut text = String::new();
                                if let Some(words) = field_display(chunk, &txn) {
                                    text.push_str(field_words(Some(&words)));
                                } else {
                                    for para in views {
                                        para.view_slice_of_raw(from, start, &mut text);
                                    }
                                }
                                parts.push((*index, text));
                                continue;
                            }
                            Words::Whole => {
                                let depth = self.package_depth.get();
                                let words = whole_words(chunk, &parts, &txn, depth);
                                parts.clear();
                                full.push_str(field_words(Some(&Any::from(words))));
                                continue;
                            }
                        };
                        let key = match change.kind {
                            crate::ChangeKind::Insertion => crate::INS,
                            crate::ChangeKind::RunPropertiesChanged => crate::format::RPR_CHANGE,
                            _ => crate::DEL,
                        };
                        let inherited = chunk.attrs.get(key).is_some_and(|value| match value {
                            Any::Array(changes) => changes.iter().any(|value| {
                                crate::queries::revision_parts(value)
                                    .is_some_and(|(id, ..)| id == change.revision_id)
                            }),
                            value => crate::queries::revision_parts(value)
                                .is_some_and(|(id, ..)| id == change.revision_id),
                        });
                        full.push_str(&revision_text(content, &change.revision_id, key, inherited));
                    }
                    if start < to {
                        for para in views {
                            para.view_slice_of_raw(start, to, &mut full);
                        }
                    }
                    full.chars().take(PREVIEW_MAX_CHARS).collect()
                };
                result.push(RevisionInfo {
                    story: story_id.to_owned(),
                    change,
                    preview,
                });
            }
        }
        Ok((result, passed))
    }
}

#[cfg(test)]
mod tests {
    use std::collections::{BTreeMap, BTreeSet, HashMap};
    use std::sync::Arc;

    use super::*;
    use crate::op::para_bounds;
    use crate::{
        ChangeKind, ChangeTarget, ColorPatch, EditCtx, FontFamilyPatch, FormatPolicy,
        InlineFormatDelta, Patch, Position, RawOp, SimpleFormat,
    };

    const DATE: &str = "2026-07-14T12:00:00Z";

    fn local() -> EditCtx {
        EditCtx::local("Local", DATE)
    }

    fn suggesting(author: &str) -> EditCtx {
        EditCtx::local(author, DATE).suggesting()
    }

    fn seed(text: &str) -> EditingDoc {
        let doc = EditingDoc::new(7);
        doc.create_story("body", text, "Normal", "left").unwrap();
        doc
    }

    fn context(doc: &EditingDoc, start: u32, end: u32) -> SelectionContextInfo {
        doc.selection_context(&StoryRange::new("body", start, end))
            .unwrap()
    }

    fn seed_font_run(text: &str, extra_fonts: &[(&str, &str)]) -> EditingDoc {
        let doc = seed(text);
        let fonts = [("ascii", "Calibri"), ("eastAsia", "SimSun")]
            .into_iter()
            .chain(extra_fonts.iter().copied())
            .map(|(slot, value)| (slot.to_owned(), Any::from(value)))
            .collect();
        let delta = InlineFormatDelta {
            other: BTreeMap::from([("fontFamily".into(), Some(Any::Map(Arc::new(fonts))))]),
            ..Default::default()
        };
        doc.format_range(
            &local(),
            StoryRange::new("body", 0, text.encode_utf16().count() as u32),
            &delta,
        )
        .unwrap();
        doc
    }

    #[test]
    fn bold_is_mixed_over_a_spanning_range_and_on_over_the_bold_range() {
        let doc = seed("hello world");
        doc.toggle_format(&local(), StoryRange::new("body", 0, 5), SimpleFormat::Bold)
            .unwrap();

        assert_eq!(context(&doc, 0, 11).bold, TriState::Mixed);
        assert_eq!(context(&doc, 0, 5).bold, TriState::On);
        assert_eq!(context(&doc, 5, 11).bold, TriState::Off);
        // Untouched toggles stay Off on every range.
        assert_eq!(context(&doc, 0, 11).italic, TriState::Off);
    }

    #[test]
    fn caret_reads_the_preceding_unit_and_the_following_at_paragraph_start() {
        let doc = seed("hello world");
        doc.toggle_format(&local(), StoryRange::new("body", 0, 5), SimpleFormat::Bold)
            .unwrap();

        // Caret after the bold run reads the unit before it.
        assert_eq!(context(&doc, 5, 5).bold, TriState::On);
        // Caret at paragraph start reads the unit after it.
        assert_eq!(context(&doc, 0, 0).bold, TriState::On);
        // Caret deep in the plain tail.
        assert_eq!(context(&doc, 8, 8).bold, TriState::Off);
    }

    #[test]
    fn value_marks_report_the_uniform_value_and_null_when_mixed() {
        let doc = seed("hello world");
        let delta = InlineFormatDelta {
            font_family: Patch::Set(FontFamilyPatch {
                ascii: "Georgia".into(),
                h_ansi: None,
            }),
            font_size: Patch::Set(14.0),
            color: Patch::Set(ColorPatch::Rgb("336699".into())),
            ..Default::default()
        };
        doc.format_range(&local(), StoryRange::new("body", 0, 5), &delta)
            .unwrap();

        let styled = context(&doc, 0, 5);
        assert_eq!(styled.font_family.as_deref(), Some("Georgia"));
        assert_eq!(styled.font_size, Some(28.0));
        assert_eq!(styled.color.as_deref(), Some("336699"));

        let spanning = context(&doc, 0, 11);
        assert_eq!(spanning.font_family, None);
        assert_eq!(spanning.font_size, None);
        assert_eq!(spanning.color, None);

        let plain = context(&doc, 6, 11);
        assert_eq!(plain.font_family, None);
        assert_eq!(plain.font_size, None);
    }

    #[test]
    fn selection_font_family_uses_selected_text_and_caret() {
        let doc = seed_font_run("abc中文", &[]);
        for (from, to, expected) in [
            (0, 3, Some("Calibri")),
            (3, 5, Some("SimSun")),
            (0, 5, None),
            (1, 1, Some("Calibri")),
            (4, 4, Some("SimSun")),
        ] {
            assert_eq!(context(&doc, from, to).font_family.as_deref(), expected);
        }

        let ascii = seed_font_run("abc", &[]);
        assert_eq!(
            context(&ascii, 1, 2).font_family.as_deref(),
            Some("Calibri")
        );
    }

    #[test]
    fn selection_font_family_respects_east_asian_theme() {
        let doc = seed_font_run("abc中文", &[("eastAsiaTheme", "minorEastAsia")]);

        assert_eq!(context(&doc, 0, 3).font_family.as_deref(), Some("Calibri"));
        assert_eq!(context(&doc, 3, 5).font_family, None);
    }

    #[test]
    fn selection_font_family_uses_live_east_asian_hint() {
        let plain = seed_font_run("é", &[]);
        let hinted = seed_font_run("é", &[("hint", "eastAsia")]);

        assert_eq!(
            context(&plain, 0, 1).font_family.as_deref(),
            Some("Calibri")
        );
        assert_eq!(
            context(&hinted, 0, 1).font_family.as_deref(),
            Some("SimSun")
        );
    }

    #[test]
    fn selection_font_family_keeps_combining_context_at_utf16_boundaries() {
        let hint = [("hint", "eastAsia")];
        let doc = seed_font_run("A𠮷x中\u{301}\u{1ab0}B", &hint);

        assert_eq!(context(&doc, 3, 3).font_family.as_deref(), Some("SimSun"));
        assert_eq!(context(&doc, 6, 7).font_family.as_deref(), Some("SimSun"));
        assert_eq!(context(&doc, 6, 8).font_family, None);
        assert_eq!(context(&doc, 7, 8).font_family.as_deref(), Some("Calibri"));

        let no_base = seed_font_run("\u{301}\u{1ab0}中", &hint);
        assert_eq!(
            context(&no_base, 1, 2).font_family.as_deref(),
            Some("Calibri")
        );
    }

    #[test]
    fn script_marks_are_tri_state_and_mutually_exclusive() {
        let doc = seed("hello world");
        doc.toggle_format(
            &local(),
            StoryRange::new("body", 0, 5),
            SimpleFormat::Superscript,
        )
        .unwrap();

        let raised = context(&doc, 0, 5);
        assert_eq!(raised.superscript, TriState::On);
        assert_eq!(raised.subscript, TriState::Off);
        assert_eq!(context(&doc, 0, 11).superscript, TriState::Mixed);
        assert_eq!(context(&doc, 3, 3).superscript, TriState::On);

        doc.toggle_format(
            &local(),
            StoryRange::new("body", 0, 5),
            SimpleFormat::Subscript,
        )
        .unwrap();
        let lowered = context(&doc, 0, 5);
        assert_eq!(lowered.superscript, TriState::Off);
        assert_eq!(lowered.subscript, TriState::On);
    }

    #[test]
    fn highlight_reports_the_uniform_palette_name() {
        let doc = seed("hello world");
        let delta = InlineFormatDelta {
            highlight: Patch::Set("FFFF00".into()),
            ..Default::default()
        };
        doc.format_range(&local(), StoryRange::new("body", 0, 5), &delta)
            .unwrap();

        assert_eq!(context(&doc, 0, 5).highlight.as_deref(), Some("yellow"));
        assert_eq!(context(&doc, 0, 11).highlight, None);
        assert_eq!(context(&doc, 6, 11).highlight, None);
    }

    #[test]
    fn paragraph_state_and_multi_paragraph_flag() {
        let doc = seed("first second");
        let split = doc
            .split_paragraph(&local(), Position::new("body", 5), None)
            .unwrap();
        doc.set_paragraph_attr(&split.first_para_id, "pStyle", Any::from("Heading1"))
            .unwrap();
        doc.set_paragraph_attr(&split.first_para_id, "indentLeft", Any::Number(720.0))
            .unwrap();

        let first = context(&doc, 0, 5);
        assert_eq!(first.para_id, split.first_para_id);
        assert_eq!(first.style_id.as_deref(), Some("Heading1"));
        assert_eq!(first.alignment.as_deref(), Some("left"));
        assert_eq!(
            first.paragraph_properties.get("indentLeft"),
            Some(&Any::Number(720.0))
        );
        assert!(!first.is_multi_paragraph);
        assert!(first.has_selection);

        // [2, 8) crosses the pilcrow at 5 into the second paragraph.
        let spanning = context(&doc, 2, 8);
        assert!(spanning.is_multi_paragraph);
        assert_eq!(spanning.para_id, split.first_para_id);

        let second = context(&doc, 7, 12);
        assert_eq!(second.para_id, split.second_para_id);
        assert_eq!(second.style_id.as_deref(), Some("Normal"));
        assert!(!second.is_multi_paragraph);
    }

    #[test]
    fn tracked_change_flags_and_single_embed() {
        let doc = seed("abc");
        doc.insert_text(
            &suggesting("Reviewer"),
            Position::new("body", 3),
            "NEW",
            FormatPolicy::Plain,
        )
        .unwrap();
        let inserted = context(&doc, 3, 6);
        assert!(inserted.in_insertion);
        assert!(!inserted.in_deletion);
        assert!(!context(&doc, 0, 3).in_insertion);

        doc.apply_raw_ops(
            "body",
            vec![RawOp::InsertEmbed {
                index: 0,
                kind: "image".into(),
                payload: vec![("src".into(), Any::from("media/image1.png"))],
                attrs: yrs::types::Attrs::new(),
            }],
            &local(),
        )
        .unwrap();
        let embed = context(&doc, 0, 1);
        assert_eq!(embed.embed_kind.as_deref(), Some("image"));
        // A wider range is not a single embed.
        assert_eq!(context(&doc, 0, 2).embed_kind, None);
        // Selecting only a pilcrow is not an embed selection.
        let pilcrow_index = doc.story_len("body").unwrap() - 1;
        assert_eq!(
            context(&doc, pilcrow_index, pilcrow_index + 1).embed_kind,
            None
        );
    }

    #[test]
    fn in_table_flags_ranges_inside_a_cell_story() {
        let doc = seed("body text");
        doc.create_story("body:t0:r0c0", "cell", "Normal", "left")
            .unwrap();
        let cell = Any::Map(Arc::new(HashMap::from([(
            "story".into(),
            Any::from("body:t0:r0c0"),
        )])));
        let row = Any::Map(Arc::new(HashMap::from([(
            "cells".into(),
            Any::Array(Arc::from(vec![cell])),
        )])));
        doc.apply_raw_ops(
            "body",
            vec![RawOp::InsertEmbed {
                index: 0,
                kind: "table".into(),
                payload: vec![("rows".into(), Any::Array(Arc::from(vec![row])))],
                attrs: yrs::types::Attrs::new(),
            }],
            &local(),
        )
        .unwrap();

        assert!(
            doc.selection_context(&StoryRange::new("body:t0:r0c0", 0, 4))
                .unwrap()
                .in_table
        );
        assert!(!context(&doc, 1, 4).in_table);
    }

    #[test]
    fn in_table_reads_the_tables_that_list_the_cell() {
        let doc = seed("body text");
        let table = |doc: &EditingDoc, parent: &str, cell_story: &str| {
            let cell = Any::Map(Arc::new(HashMap::from([(
                "story".into(),
                Any::from(cell_story),
            )])));
            let row = Any::Map(Arc::new(HashMap::from([(
                "cells".into(),
                Any::Array(Arc::from(vec![cell])),
            )])));
            doc.apply_raw_ops(
                parent,
                vec![RawOp::InsertEmbed {
                    index: 0,
                    kind: "table".into(),
                    payload: vec![("rows".into(), Any::Array(Arc::from(vec![row])))],
                    attrs: yrs::types::Attrs::new(),
                }],
                &local(),
            )
            .unwrap();
        };
        for story in [
            "body:t0:r0c0",
            "body:t0:r0c0:t0:r0c0",
            "body:t1:r0c0",
            "custom-cell",
        ] {
            doc.create_story(story, "cell", "Normal", "left").unwrap();
        }
        table(&doc, "body", "body:t0:r0c0");
        table(&doc, "body:t0:r0c0", "body:t0:r0c0:t0:r0c0");
        table(&doc, "body:t0:r0c0", "custom-cell");
        let in_table = |story: &str| {
            doc.selection_context(&StoryRange::new(story, 0, 1))
                .unwrap()
                .in_table
        };
        assert!(in_table("body:t0:r0c0"));
        assert!(in_table("body:t0:r0c0:t0:r0c0"), "a nested table's cell");
        assert!(in_table("custom-cell"), "a cell whose name names no parent");
        assert!(!in_table("body:t1:r0c0"), "no table lists it");
        assert!(!in_table("body"));
    }

    #[test]
    fn suggested_insert_and_delete_show_up_in_list_revisions() {
        let doc = seed("alpha beta");
        let insert = doc
            .insert_text(
                &suggesting("Alice"),
                Position::new("body", 10),
                " INSERTED",
                FormatPolicy::Plain,
            )
            .unwrap();
        let delete = doc
            .delete_range(&suggesting("Bob"), StoryRange::new("body", 0, 5))
            .unwrap();

        let revisions = doc.list_revisions().unwrap();
        assert_eq!(revisions.len(), 2);

        let deletion = &revisions[0];
        assert_eq!(deletion.change.kind, ChangeKind::Deletion);
        assert_eq!(deletion.change.author, "Bob");
        assert_eq!(deletion.change.date, DATE);
        assert_eq!(deletion.change.revision_id, delete.revision_ids[0]);
        assert_eq!(deletion.story, "body");
        assert_eq!(deletion.preview, "alpha");

        let insertion = &revisions[1];
        assert_eq!(insertion.change.kind, ChangeKind::Insertion);
        assert_eq!(insertion.change.author, "Alice");
        assert_eq!(insertion.change.revision_id, insert.revision_ids[0]);
        assert_eq!(insertion.preview, " INSERTED");

        // Plain edits never appear.
        let plain = seed("plain");
        plain
            .insert_text(&local(), Position::new("body", 5), "!", FormatPolicy::Plain)
            .unwrap();
        assert!(plain.list_revisions().unwrap().is_empty());
    }

    #[test]
    fn list_revisions_rereads_only_changed_stories_and_lists_what_a_fresh_read_does() {
        let doc = seed("alpha beta");
        for story in ["body:t0:r0c0", "body:t0:r1c0", "notes"] {
            doc.create_story(story, "cell text", "Normal", "left")
                .unwrap();
        }
        let cell = |story: &str| {
            Any::Map(Arc::new(HashMap::from([(
                "story".into(),
                Any::from(story),
            )])))
        };
        let row = |story: &str| {
            Any::Map(Arc::new(HashMap::from([(
                "cells".into(),
                Any::Array(Arc::from(vec![cell(story)])),
            )])))
        };
        doc.apply_raw_ops(
            "body",
            vec![RawOp::InsertEmbed {
                index: 0,
                kind: "table".into(),
                payload: vec![(
                    "rows".into(),
                    Any::Array(Arc::from(vec![row("body:t0:r0c0"), row("body:t0:r1c0")])),
                )],
                attrs: yrs::types::Attrs::new(),
            }],
            &local(),
        )
        .unwrap();
        let fresh = |doc: &EditingDoc| {
            let mut cached = std::mem::take(&mut *doc.revision_lists.lock().unwrap());
            let listed = doc.list_revisions().unwrap();
            std::mem::swap(&mut cached, &mut *doc.revision_lists.lock().unwrap());
            listed
        };
        let listed = |doc: &EditingDoc| {
            REVISION_LISTS_READ.with(|read| read.set(0));
            let listed = doc.list_revisions().unwrap();
            let read = REVISION_LISTS_READ.with(|read| read.get());
            assert_eq!(listed, fresh(doc));
            doc.list_revisions().unwrap();
            (listed, read)
        };
        let insert = |story: &str, at: u32, text: &str, ctx: &EditCtx| {
            doc.insert_text(ctx, Position::new(story, at), text, FormatPolicy::Plain)
                .unwrap()
        };
        let suggested = insert("body:t0:r0c0", 4, "INS", &suggesting("Alice"));
        doc.delete_range(&suggesting("Bob"), StoryRange::new("body:t0:r1c0", 0, 4))
            .unwrap();
        assert_eq!(listed(&doc).0.len(), 2);

        let (_, read) = listed(&doc);
        assert_eq!(read, 0, "nothing changed, so every story is reused");

        insert("body", 8, "x", &local());
        let (revisions, read) = listed(&doc);
        assert_eq!(
            (revisions.len(), read),
            (2, 0),
            "plain text typed into the body, which lists nothing, adds nothing"
        );
        doc.delete_range(&local(), StoryRange::new("body", 8, 9))
            .unwrap();
        let (revisions, read) = listed(&doc);
        assert_eq!(
            (revisions.len(), read),
            (2, 1),
            "only the body is read again"
        );
        insert("body:t0:r1c0", 0, "y", &local());
        let (_, read) = listed(&doc);
        assert_eq!(read, 1, "a story that lists revisions is read again");

        insert("body:t0:r0c0", 0, "more ", &suggesting("Alice"));
        let (revisions, read) = listed(&doc);
        assert_eq!(read, 1);
        assert_eq!(revisions.len(), 3);
        insert("body", 0, "Suggested ", &suggesting("Dan"));
        let (revisions, read) = listed(&doc);
        assert_eq!(read, 1, "a suggested insertion marks the body");
        assert_eq!(revisions.len(), 4);

        doc.accept_change(
            &local(),
            &ChangeTarget::Revision(suggested.revision_ids[0].clone()),
        )
        .unwrap();
        assert_eq!(listed(&doc).0.len(), 3);

        doc.delete_story("notes").unwrap();
        doc.create_story("notes", "again", "Normal", "left")
            .unwrap();
        insert("notes", 0, "N", &suggesting("Carol"));
        let (revisions, _) = listed(&doc);
        assert!(revisions.iter().any(|revision| revision.story == "notes"));
    }

    #[test]
    fn revision_stamps_include_dates_from_adjacent_same_author_insertions() {
        let doc = seed("alpha");
        let first = doc
            .insert_text(
                &suggesting("Alice"),
                Position::new("body", 5),
                " first",
                FormatPolicy::Plain,
            )
            .unwrap();
        let later = "2026-07-14T12:01:00Z";
        let second = doc
            .insert_text(
                &EditCtx::local("Alice", later).suggesting(),
                Position::new("body", 11),
                " second",
                FormatPolicy::Plain,
            )
            .unwrap();
        assert_eq!(second.revision_ids, first.revision_ids);
        let listed = doc.list_revisions().unwrap();
        assert_eq!(listed.len(), 1);
        assert_eq!(listed[0].change.date, DATE);
        let id = first.revision_ids[0].clone();
        assert_eq!(
            doc.revision_stamps(&[id.clone(), "missing".into()])
                .unwrap(),
            BTreeMap::from([(
                id,
                BTreeSet::from([
                    ("Alice".into(), DATE.into()),
                    ("Alice".into(), later.into()),
                ]),
            )])
        );
    }

    #[test]
    fn revision_stamps_collect_text_and_paragraph_stamps_across_stories() {
        let doc = seed("alpha");
        doc.create_story("header", "x", "Normal", "left").unwrap();
        let stamp = |author: &str| {
            Any::Map(Arc::new(HashMap::from([
                ("id".into(), Any::from("shared")),
                ("author".into(), Any::from(author)),
                ("date".into(), Any::from(DATE)),
            ])))
        };
        doc.apply_raw_ops(
            "body",
            vec![RawOp::Format {
                index: 0,
                len: 5,
                attrs: yrs::types::Attrs::from([
                    (crate::INS.into(), stamp("Insert")),
                    (crate::DEL.into(), stamp("Delete")),
                ]),
            }],
            &local(),
        )
        .unwrap();
        doc.apply_raw_ops(
            "header",
            vec![
                RawOp::SetEmbedAttr {
                    index: 1,
                    key: crate::PPR_INS.into(),
                    value: stamp("Mark insert"),
                },
                RawOp::SetEmbedAttr {
                    index: 1,
                    key: crate::PPR_DEL.into(),
                    value: stamp("Mark delete"),
                },
                RawOp::SetEmbedAttr {
                    index: 1,
                    key: crate::PPR_CHANGE.into(),
                    value: Any::Array(Arc::from(vec![
                        stamp("Properties"),
                        stamp("Properties again"),
                    ])),
                },
            ],
            &local(),
        )
        .unwrap();
        let expected: BTreeSet<(String, String)> = [
            "Insert",
            "Delete",
            "Mark insert",
            "Mark delete",
            "Properties",
            "Properties again",
        ]
        .into_iter()
        .map(|author| (author.to_owned(), DATE.to_owned()))
        .collect();
        assert_eq!(
            doc.revision_stamps(&["shared".into()]).unwrap(),
            BTreeMap::from([("shared".into(), expected)])
        );
    }

    #[test]
    fn listed_revisions_match_their_per_change_reads() {
        let doc = seed("alpha beta gamma delta epsilon zeta eta theta iota kappa");
        for at in [45, 36, 27, 18, 11, 5] {
            doc.split_paragraph(&local(), Position::new("body", at), None)
                .unwrap();
        }
        doc.insert_text(
            &suggesting("Alice"),
            Position::new("body", 2),
            "one",
            FormatPolicy::Plain,
        )
        .unwrap();
        doc.delete_range(&suggesting("Bob"), StoryRange::new("body", 14, 18))
            .unwrap();
        doc.split_paragraph(&suggesting("Carol"), Position::new("body", 26), None)
            .unwrap();
        doc.insert_text(
            &suggesting("Dan"),
            Position::new("body", 40),
            "two",
            FormatPolicy::Plain,
        )
        .unwrap();
        let last = doc
            .locate(&doc.loc_at(&Position::new("body", u32::MAX)).unwrap())
            .unwrap();
        doc.delete_range(
            &suggesting("Eve"),
            StoryRange::new("body", last.index - 3, last.index),
        )
        .unwrap();

        let revisions = doc.list_revisions().unwrap();
        assert!(revisions.len() >= 5);
        for revision in &revisions {
            let range = &revision.change.range;
            for loc in [&range.start, &range.end] {
                let position = doc.locate(loc).unwrap();
                assert_eq!(&doc.loc_at(&position).unwrap(), loc);
            }
            let preview: String = if matches!(
                revision.change.kind,
                ChangeKind::ParagraphMarkInsertion | ChangeKind::ParagraphMarkDeletion
            ) {
                String::new()
            } else {
                doc.text_between(range, TextView::Raw)
                    .unwrap()
                    .chars()
                    .take(PREVIEW_MAX_CHARS)
                    .collect()
            };
            assert_eq!(revision.preview, preview, "{revision:?}");
        }

        let txn = doc.yrs_doc().transact();
        let story = crate::story_ref(&txn, "body").unwrap();
        let bounds = para_bounds(&story, &txn);
        let len = bounds.last().unwrap().pilcrow;
        for index in 0..=len + 2 {
            let naive = bounds
                .iter()
                .find(|bounds| index <= bounds.pilcrow)
                .unwrap_or(bounds.last().unwrap());
            let loc = crate::op::loc_in_bounds("body", &bounds, index).unwrap();
            assert_eq!(loc.para, naive.para_id, "index {index}");
            assert_eq!(
                loc.offset,
                index
                    .min(naive.pilcrow)
                    .saturating_sub(naive.start)
                    .min(naive.len())
            );
        }
    }

    #[test]
    fn a_field_in_a_tracked_change_is_listed_with_the_words_it_shows() {
        let run = |text: &str| format!(r#"<w:r><w:t xml:space="preserve">{text}</w:t></w:r>"#);
        let field = |code: &str, result: &str| {
            let [begin, separate, end] = ["begin", "separate", "end"]
                .map(|kind| format!(r#"<w:r><w:fldChar w:fldCharType="{kind}"/></w:r>"#));
            format!(
                r#"{begin}<w:r><w:instrText xml:space="preserve"> {code} </w:instrText></w:r>{separate}{result}{end}"#
            )
        };
        let control = |content: &str| {
            format!("<w:sdt><w:sdtPr/><w:sdtContent>{content}</w:sdtContent></w:sdt>")
        };
        let simple = format!(
            r#"<w:fldSimple w:instr=" REF Terms ">{}</w:fldSimple>"#,
            run("Terms")
        );
        let link = field(r#"HYPERLINK \l "Terms""#, &run("Terms"));
        let empty = field("REF Terms", "");
        let words = "word ".repeat(20);
        for (name, change, expected) in [
            ("plain words", run("plain"), "plain"),
            (
                "link",
                format!("{}{link}{}", run("see "), run(" now")),
                "see Terms now",
            ),
            ("link alone", link.clone(), "Terms"),
            ("simple field", simple.clone(), "Terms"),
            ("two fields", format!("{link}{simple}"), "TermsTerms"),
            (
                "long result",
                field("REF Terms", &run(&words)),
                &words[..PREVIEW_MAX_CHARS],
            ),
            ("empty result", format!("{}{empty}", run("a")), "a\u{FFFC}"),
            (
                "only spaces",
                field("FORMTEXT", &run("\u{2002}\u{2002}")),
                "\u{FFFC}",
            ),
            (
                "note",
                format!(r#"{}<w:r><w:footnoteReference w:id="2"/></w:r>"#, run("a")),
                "a\u{FFFC}",
            ),
            (
                "line break",
                format!("{}<w:r><w:br/></w:r>", run("a")),
                "a\n",
            ),
            (
                "control",
                control(&format!("{}{simple}", run("see "))),
                "see Terms",
            ),
            (
                "control after a field",
                format!("{link}{}", control(&run(" now"))),
                "Terms now",
            ),
            (
                "empty result in a control",
                control(&format!("{}{empty}", run("a"))),
                "a\u{FFFC}",
            ),
        ] {
            for tag in ["ins", "del"] {
                let change = if tag == "del" {
                    change
                        .replace("w:t>", "w:delText>")
                        .replace("<w:t ", "<w:delText ")
                        .replace("w:instrText", "w:delInstrText")
                } else {
                    change.clone()
                };
                let body = format!(
                    r#"<w:p>{}<w:{tag} w:id="7" w:author="Ada" w:date="{DATE}">{change}</w:{tag}>{}</w:p>"#,
                    run("Before "),
                    run(" after")
                );
                let doc = EditingDoc::new(7);
                let bytes = crate::seed::fixture::Package::new(&body).bytes();
                docx_parse::xml::with_fields_in_changes(true, || {
                    crate::seed_from_docx(&doc, &bytes).unwrap();
                    let listed = doc.list_revisions().unwrap();
                    let previews: Vec<_> =
                        listed.iter().map(|listed| &listed.preview[..]).collect();
                    assert_eq!(previews, [expected], "{name}, {tag}");
                });
            }
        }
    }

    #[test]
    fn a_deleted_field_is_listed_with_its_result_in_order_and_without_its_instruction() {
        let run = |text: &str| format!(r#"<w:r><w:t xml:space="preserve">{text}</w:t></w:r>"#);
        let code = |text: &str| {
            format!(r#"<w:r><w:instrText xml:space="preserve">{text}</w:instrText></w:r>"#)
        };
        let [begin, separate, end] = ["begin", "separate", "end"]
            .map(|kind| format!(r#"<w:r><w:fldChar w:fldCharType="{kind}"/></w:r>"#));
        let simple = |text: &str| {
            format!(
                r#"<w:fldSimple w:instr=" REF State ">{}</w:fldSimple>"#,
                run(text)
            )
        };
        let link = format!(
            r#"<w:hyperlink w:anchor="Terms">{}</w:hyperlink>"#,
            run("Terms")
        );
        for (name, instruction, result, expected) in [
            (
                "a field in the instruction",
                format!(
                    "{}{}{}",
                    code(" IF "),
                    simple("Draft"),
                    code(r#" = "x" "a" "b" "#)
                ),
                run("Approved"),
                "Approved",
            ),
            (
                "a field between words",
                code(" QUOTE "),
                format!("{}{}{}", run("see "), simple("Draft"), run(" now")),
                "see Draft now",
            ),
            (
                "a link between words",
                code(" QUOTE "),
                format!("{}{link}{}", run("see "), run(" now")),
                "see Terms now",
            ),
        ] {
            let body = format!("<w:p>{begin}{instruction}{separate}{result}{end}</w:p>");
            let doc = EditingDoc::new(7);
            let bytes = crate::seed::fixture::Package::new(&body).bytes();
            crate::seed_from_docx(&doc, &bytes).unwrap();
            let length = {
                let txn = doc.yrs_doc().transact();
                let story = story_ref(&txn, "body").unwrap();
                para_bounds(&story, &txn)[0].pilcrow
            };
            doc.delete_range(
                &EditCtx::local("Ada", DATE).suggesting(),
                StoryRange::new("body", 0, length),
            )
            .unwrap();
            let listed = doc.list_revisions().unwrap();
            let previews: Vec<_> = listed.iter().map(|listed| &listed.preview[..]).collect();
            assert_eq!(previews, [expected], "{name}");
        }
    }

    #[test]
    fn a_deleted_field_is_listed_with_what_it_shows() {
        let run = |text: &str| format!(r#"<w:r><w:t xml:space="preserve">{text}</w:t></w:r>"#);
        let field = |instruction: &str, result: &str| {
            let [begin, separate, end] = ["begin", "separate", "end"]
                .map(|kind| format!(r#"<w:r><w:fldChar w:fldCharType="{kind}"/></w:r>"#));
            format!("{begin}{instruction}{separate}{result}{end}")
        };
        let code = |text: &str| {
            format!(r#"<w:r><w:instrText xml:space="preserve"> {text} </w:instrText></w:r>"#)
        };
        let simple = |text: &str| {
            format!(
                r#"<w:fldSimple w:instr=" REF State ">{}</w:fldSimple>"#,
                run(text)
            )
        };
        let link =
            |content: &str| format!(r#"<w:hyperlink w:anchor="Terms">{content}</w:hyperlink>"#);
        let styles = concat!(
            r#"<w:styles xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">"#,
            r#"<w:style w:type="character" w:styleId="Gone"><w:name w:val="Gone"/>"#,
            r#"<w:rPr><w:vanish/></w:rPr></w:style></w:styles>"#
        );
        let hidden = field(
            &code("QUOTE"),
            r#"<w:r><w:rPr><w:rStyle w:val="Gone"/></w:rPr><w:t>Hidden</w:t></w:r>"#,
        );
        let control = format!(
            "<w:sdt><w:sdtPr/><w:sdtContent>{}</w:sdtContent></w:sdt>",
            field(&code("QUOTE"), &run("inner"))
        );
        let numbers = |to: usize| (0..to).map(|number| format!("{number} "));
        let many: String = numbers(40).collect();
        let vanished = format!(
            "<w:r><w:rPr><w:vanish/></w:rPr><w:t>{}</w:t></w:r>",
            "Draft".repeat(16)
        );
        let (mut said, mut asked) = (Vec::new(), Vec::new());
        for (name, body, units, expected) in [
            (
                "a style hides a field in it",
                field(
                    &code("QUOTE"),
                    &format!(
                        "{}{}{hidden}{}",
                        run("see "),
                        link(&run("Terms")),
                        run(" now")
                    ),
                ),
                None,
                "see Terms now",
            ),
            (
                "a control in a link holds a field",
                field(
                    &code("QUOTE"),
                    &format!(
                        "{}{}{}",
                        run("see "),
                        link(&format!("{}{control}", run("Terms"))),
                        run(" now")
                    ),
                ),
                None,
                "Termssee inner now",
            ),
            (
                "only an operand of its instruction",
                field(
                    &format!("{}{}{}", code("IF"), simple("Draft"), code(r#"= "x""#)),
                    &run("Approved"),
                ),
                Some(1),
                "\u{FFFC}",
            ),
            (
                "very many fields",
                field(
                    &code("QUOTE"),
                    &numbers(3_000)
                        .map(|number| simple(&number))
                        .collect::<String>(),
                ),
                None,
                &many[..PREVIEW_MAX_CHARS],
            ),
            (
                "a long hidden run before a link",
                field(
                    &code("QUOTE"),
                    &format!("{vanished}{}", link(&run("Final"))),
                ),
                None,
                "Final",
            ),
            (
                "a tab in its text",
                field(
                    &code("QUOTE"),
                    &format!("{}{}", run("A&#9;B"), link(&run("C"))),
                ),
                None,
                "A\tBC",
            ),
        ] {
            let doc = EditingDoc::new(7);
            let bytes = crate::seed::fixture::Package::new(&format!("<w:p>{body}</w:p>"))
                .styles(styles)
                .bytes();
            crate::seed_from_docx(&doc, &bytes).unwrap();
            let length = {
                let txn = doc.yrs_doc().transact();
                let story = story_ref(&txn, "body").unwrap();
                para_bounds(&story, &txn)[0].pilcrow
            };
            doc.delete_range(
                &EditCtx::local("Ada", DATE).suggesting(),
                StoryRange::new("body", 0, units.unwrap_or(length)),
            )
            .unwrap();
            let listed = doc.list_revisions().unwrap();
            let previews: Vec<_> = listed.into_iter().map(|listed| listed.preview).collect();
            said.push((name, previews));
            asked.push((name, vec![expected.to_owned()]));
        }
        assert_eq!(said, asked);
    }

    #[test]
    fn a_part_whose_field_is_gone_stays_where_it_stands() {
        let field = |result: &str| {
            let [begin, separate, end] = ["begin", "separate", "end"]
                .map(|kind| format!(r#"<w:r><w:fldChar w:fldCharType="{kind}"/></w:r>"#));
            format!("{begin}<w:r><w:instrText> QUOTE </w:instrText></w:r>{separate}{result}{end}")
        };
        let run = |text: &str| format!(r#"<w:r><w:t xml:space="preserve">{text}</w:t></w:r>"#);
        let link =
            |text: &str| format!(r#"<w:hyperlink w:anchor="Top">{}</w:hyperlink>"#, run(text));
        let first = field(&format!("{}{}", run("x"), link("A")));
        let second = field(&format!("{}{}", run("see "), link("B")));
        let body = format!("<w:p>{first}{second}</w:p><w:p>{}</w:p>", field(&link("C")));
        let doc = EditingDoc::new(7);
        let bytes = crate::seed::fixture::Package::new(&body).bytes();
        crate::seed_from_docx(&doc, &bytes).unwrap();
        for (start, end) in [(1, 2), (3, 4)] {
            doc.delete_range(&local(), StoryRange::new("body", start, end))
                .unwrap();
        }
        doc.delete_range(
            &EditCtx::local("Ada", DATE).suggesting(),
            StoryRange::new("body", 0, 5),
        )
        .unwrap();
        let listed = doc.list_revisions().unwrap();
        let previews: Vec<_> = listed.iter().map(|listed| &listed.preview[..]).collect();
        assert_eq!(previews, ["Asee BC"]);
    }

    #[test]
    fn paragraph_mark_revision_is_listed_with_its_kind() {
        let doc = seed("one two");
        doc.split_paragraph(&suggesting("Alice"), Position::new("body", 3), None)
            .unwrap();
        let revisions = doc.list_revisions().unwrap();
        assert_eq!(revisions.len(), 1);
        assert_eq!(revisions[0].change.kind, ChangeKind::ParagraphMarkInsertion);
        assert_eq!(revisions[0].change.author, "Alice");
        assert_eq!(revisions[0].preview, "");
    }

    #[test]
    fn undo_and_redo_depths_track_the_stacks() {
        let doc = seed("abc");
        let mut undo = doc.undo_manager();
        assert_eq!((undo.undo_depth(), undo.redo_depth()), (0, 0));

        doc.insert_text(&local(), Position::new("body", 3), "!", FormatPolicy::Plain)
            .unwrap();
        assert_eq!(undo.undo_depth(), 1);
        assert_eq!(undo.redo_depth(), 0);

        assert!(undo.undo());
        assert_eq!(undo.undo_depth(), 0);
        assert_eq!(undo.redo_depth(), 1);

        assert!(undo.redo());
        assert_eq!((undo.undo_depth(), undo.redo_depth()), (1, 0));
    }
}
