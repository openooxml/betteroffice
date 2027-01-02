//! Versioned paragraph projections and the target resolver shared by reads, edit batches and the
//! legacy agent helpers.
//!
//! A projection gives each paragraph of a story its text in one revision view. Offsets are
//! half-open UTF-16 positions into that text: every inline atom (hard break, image, control, note
//! reference, field, other embed) occupies one U+FFFC, tabs stay `\t`, and neither the paragraph
//! mark nor the block embeds leading a paragraph are part of it. The accepted view shows pending
//! insertions and hides pending deletions; the original view does the reverse.

use std::collections::{BTreeMap, HashMap, HashSet};
use std::ops::Range;
use std::rc::Rc;
use std::sync::Arc;
use std::sync::atomic::Ordering;

use serde::{Deserialize, Serialize};
use yrs::{Any, Map, MapRef, Out, ReadTxn, Transact};

use crate::batch::{
    DocumentVersion, EditFailure, EditFailureCode, EditRefusal, EditTarget, cell_has_no_story,
    failure, refusal,
};
use crate::content_controls::Inventory;
use crate::format::{InlineFormatDelta, RPR_CHANGE};
use crate::ops::{ChunkKind, capture_pilcrow, utf16_len};
use crate::policy::Ownership;
use crate::queries::SelectionInfo;
use crate::segments::is_block_embed;
use crate::sticky_positions::sticky_offset;
use crate::stories::{AllStories, StorySelection, select_stories};
use crate::{
    DEL, EditCtx, EditingDoc, INS, KIND_KEY, Loc, LocRange, OpError, OpResult, PPR_CHANGE, PPR_DEL,
    PPR_INS, RawOp, StoryRange, map_string, story_ref,
};

pub use docx_parse::image::DrawingProperties;

/// Paragraphs one read may return.
const READ_PARAGRAPH_LIMIT: usize = 65_536;
/// UTF-16 units of text one read may return.
const READ_TEXT_LIMIT: usize = 8_388_608;
/// Matches a search returns when the request names no limit.
const FIND_DEFAULT_LIMIT: u32 = 100;
/// Matches one search may return.
const FIND_MAX_LIMIT: u32 = 10_000;

/// Which revision projection a read or target uses.
#[derive(Clone, Copy, Debug, Default, Deserialize, Eq, Hash, PartialEq, Serialize)]
#[serde(rename_all = "camelCase")]
pub enum EditTextView {
    /// Pending insertions included, pending deletions excluded.
    #[default]
    Accepted,
    /// Pending deletions included, pending insertions excluded.
    Original,
}

/// One paragraph addressed by story and paragraph id.
#[derive(Clone, Debug, Deserialize, Eq, PartialEq, Serialize)]
#[serde(rename_all = "camelCase", deny_unknown_fields)]
pub struct ParagraphTarget {
    pub story: String,
    pub para_id: String,
}

/// A UTF-16 offset into one paragraph's projected text.
#[derive(Clone, Debug, Deserialize, Eq, PartialEq, Serialize)]
#[serde(rename_all = "camelCase", deny_unknown_fields)]
pub struct TextPosition {
    pub para_id: String,
    pub offset: u32,
}

/// A half-open range of projected text in one story and view.
#[derive(Clone, Debug, Deserialize, Eq, PartialEq, Serialize)]
#[serde(rename_all = "camelCase", deny_unknown_fields)]
pub struct TextRange {
    pub story: String,
    pub start: TextPosition,
    pub end: TextPosition,
    pub view: EditTextView,
}

/// Where a search looks.
#[derive(Clone, Debug, Deserialize, Eq, PartialEq, Serialize)]
#[serde(tag = "kind", rename_all = "camelCase", deny_unknown_fields)]
#[non_exhaustive]
pub enum SearchScope {
    Story { story: String },
    Paragraph(ParagraphTarget),
}

/// The text a step addresses.
#[derive(Clone, Debug, Deserialize, Eq, PartialEq, Serialize)]
#[serde(tag = "kind", rename_all = "camelCase", deny_unknown_fields)]
#[non_exhaustive]
pub enum TextTarget {
    /// The paragraph's whole accepted-view text.
    Paragraph(ParagraphTarget),
    /// An explicit range within one paragraph.
    Range(TextRange),
    /// The one exact, case-sensitive, paragraph-local match of `text` in `within`.
    Search {
        text: String,
        within: SearchScope,
        view: EditTextView,
    },
}

impl TextTarget {
    /// The story the target addresses.
    pub(crate) fn story(&self) -> &str {
        match self {
            Self::Paragraph(paragraph) => paragraph.story.as_str(),
            Self::Range(range) => range.story.as_str(),
            Self::Search { within, .. } => match within {
                SearchScope::Story { story } => story.as_str(),
                SearchScope::Paragraph(paragraph) => paragraph.story.as_str(),
            },
        }
    }
}

/// What an inline atom in projected text stands for.
#[derive(Clone, Copy, Debug, Deserialize, Eq, PartialEq, Serialize)]
#[serde(rename_all = "camelCase")]
#[non_exhaustive]
pub enum AtomKind {
    LineBreak,
    Image,
    ContentControl,
    NoteReference,
    Field,
    Other,
}

/// One U+FFFC in projected text that stands for an inline atom.
#[derive(Clone, Debug, Deserialize, Eq, PartialEq, Serialize)]
#[serde(rename_all = "camelCase")]
pub struct TextAtom {
    pub offset: u32,
    pub kind: AtomKind,
    #[serde(default, skip_serializing_if = "Option::is_none")]
    #[serde(deserialize_with = "docx_parse::json::by_message")]
    pub drawing: Option<DrawingProperties>,
    #[serde(default, skip_serializing_if = "Vec::is_empty")]
    #[serde(deserialize_with = "docx_parse::json::by_message")]
    pub drawings: Vec<DrawingProperties>,
}

/// The drawing's `wp:docPr` facts; an image's title, description and placement come from its
/// live `title`, `alt` and `wrapType`, which image edits change and saves write.
fn drawing_properties<T: ReadTxn>(
    kind: &str,
    map: Option<&MapRef>,
    txn: &T,
) -> Option<DrawingProperties> {
    let map = map?;
    let payload = ["docPr", "title", "alt", "wrapType"]
        .into_iter()
        .filter_map(|key| match map.get(txn, key) {
            Some(Out::Any(value)) => Some((key.to_owned(), value)),
            _ => None,
        })
        .collect();
    drawing_from_payload(&payload, kind == "image")
}

pub(crate) fn drawing_from_payload(
    payload: &HashMap<String, Any>,
    image: bool,
) -> Option<DrawingProperties> {
    let Any::Map(properties) = payload.get("docPr")? else {
        return None;
    };
    let text = |key: &str| match properties.get(key) {
        Some(Any::String(value)) if !value.is_empty() => Some(value.to_string()),
        _ => None,
    };
    let live = |key: &str| match payload.get(key) {
        Some(Any::String(value)) if !value.is_empty() => Some(value.to_string()),
        _ => None,
    };
    let (title, descr) = if image {
        (live("title"), live("alt"))
    } else {
        (text("title"), text("descr"))
    };
    let wrap = if image {
        Some(live("wrapType").unwrap_or_else(|| "inline".to_owned()))
    } else {
        None
    };
    let flag = |key: &str| matches!(properties.get(key), Some(Any::Bool(true)));
    let placement = match (wrap.as_deref(), text("placement").as_deref()) {
        (Some("inline"), _) => docx_parse::image::DrawingPlacement::Inline,
        (Some(_), _) | (None, Some("anchor")) => docx_parse::image::DrawingPlacement::Anchor,
        _ => docx_parse::image::DrawingPlacement::Inline,
    };
    let drawing_type = match text("type").as_deref() {
        Some("picture") => docx_parse::image::DrawingType::Picture,
        Some("shape") => docx_parse::image::DrawingType::Shape,
        Some("textBox") => docx_parse::image::DrawingType::TextBox,
        Some("group") => docx_parse::image::DrawingType::Group,
        Some("chart") => docx_parse::image::DrawingType::Chart,
        Some("diagram") => docx_parse::image::DrawingType::Diagram,
        _ => docx_parse::image::DrawingType::Other,
    };
    Some(DrawingProperties {
        doc_pr_id: text("docPrId"),
        name: text("name"),
        title,
        descr,
        hidden: flag("hidden"),
        decorative: flag("decorative"),
        placement,
        drawing_type,
    })
}

fn control_drawings<T: ReadTxn>(
    kind: &str,
    map: Option<&MapRef>,
    txn: &T,
    view: EditTextView,
) -> Vec<DrawingProperties> {
    if kind != "sdt" {
        return Vec::new();
    }
    let Some(Out::Any(Any::Array(content))) = map.and_then(|map| map.get(txn, "content")) else {
        return Vec::new();
    };
    let mut pending: Vec<&Any> = content.iter().rev().collect();
    let mut drawings = Vec::new();
    while let Some(item) = pending.pop() {
        let Any::Map(item) = item else {
            continue;
        };
        let attrs = match item.get("attrs") {
            Some(Any::Map(attrs)) => Some(attrs),
            _ => None,
        };
        let active = |key| {
            attrs
                .and_then(|attrs| attrs.get(key))
                .is_some_and(|value| *value != Any::Null)
        };
        if !visible(view, active(INS), active(DEL)) {
            continue;
        }
        let Some(Any::Map(payload)) = item.get("payload") else {
            continue;
        };
        if matches!(item.get("kind"), Some(Any::String(kind)) if kind.as_ref() == "sdt") {
            if let Some(Any::Array(content)) = payload.get("content") {
                pending.extend(content.iter().rev());
            }
        } else if let Some(drawing) = drawing_from_payload(
            payload,
            matches!(item.get("kind"), Some(Any::String(kind)) if kind.as_ref() == "image"),
        ) {
            drawings.push(drawing);
        }
    }
    drawings
}

#[derive(Clone, Debug, Deserialize, Eq, PartialEq, Serialize)]
#[serde(rename_all = "camelCase")]
pub struct ParagraphList {
    pub marker: Option<String>,
    pub level: u8,
    pub num_id: String,
    pub format: String,
}

/// One paragraph's projected text.
#[derive(Clone, Debug, Deserialize, Eq, PartialEq, Serialize)]
#[serde(rename_all = "camelCase")]
pub struct ParagraphText {
    pub story: String,
    pub para_id: String,
    pub text: String,
    #[serde(default, skip_serializing_if = "Option::is_none")]
    pub style_id: Option<String>,
    #[serde(default)]
    pub outline_level: Option<u8>,
    #[serde(default)]
    pub list: Option<ParagraphList>,
    pub atoms: Vec<TextAtom>,
}

#[derive(Clone, Debug, Deserialize, Eq, PartialEq, Serialize)]
#[serde(rename_all = "camelCase", deny_unknown_fields)]
pub struct ReadParagraphsRequest {
    /// Defaults to `body`; child stories are never included implicitly.
    #[serde(default)]
    pub story: Option<String>,
    /// Restricts the read to these paragraphs, returned in story order.
    #[serde(default)]
    pub para_ids: Option<Vec<String>>,
    pub view: EditTextView,
}

#[derive(Clone, Debug, Deserialize, Eq, PartialEq, Serialize)]
#[serde(rename_all = "camelCase")]
pub struct ReadParagraphsResponse {
    pub version: DocumentVersion,
    pub view: EditTextView,
    pub paragraphs: Vec<ParagraphText>,
}

#[derive(Clone, Debug, Deserialize, Eq, PartialEq, Serialize)]
#[serde(rename_all = "camelCase", deny_unknown_fields)]
pub struct ReadStoriesRequest {
    /// Every story, in id order, when absent.
    #[serde(default)]
    pub stories: Option<StorySelection>,
    /// Match listed kinds against each story's root rather than the story itself.
    #[serde(default)]
    pub by_root: bool,
    pub view: EditTextView,
    /// Refuses with `stale-version` when the document is at another version.
    #[serde(default)]
    pub expect_version: Option<DocumentVersion>,
}

/// One story's paragraphs, or why it could not be read.
#[derive(Clone, Debug, PartialEq)]
pub enum StoryText {
    Read {
        story: String,
        paragraphs: Vec<ParagraphText>,
    },
    Refused {
        story: String,
        failure: EditFailure,
    },
}

impl Serialize for StoryText {
    fn serialize<S: serde::Serializer>(&self, serializer: S) -> Result<S::Ok, S::Error> {
        use serde::ser::SerializeStruct;
        let mut state = serializer.serialize_struct("StoryText", 3)?;
        match self {
            Self::Read { story, paragraphs } => {
                state.serialize_field("story", story)?;
                state.serialize_field("ok", &true)?;
                state.serialize_field("paragraphs", paragraphs)?;
            }
            Self::Refused { story, failure } => {
                state.serialize_field("story", story)?;
                state.serialize_field("ok", &false)?;
                state.serialize_field("failure", failure)?;
            }
        }
        state.end()
    }
}

#[derive(Clone, Debug, PartialEq, Serialize)]
#[serde(rename_all = "camelCase")]
pub struct ReadStoriesResponse {
    pub version: DocumentVersion,
    pub view: EditTextView,
    pub stories: Vec<StoryText>,
    /// The read limits stopped the read before the next selected story; a story larger than the
    /// limits on its own is refused with `limit-exceeded` instead.
    pub truncated: bool,
}

#[derive(Clone, Debug, Deserialize, Eq, PartialEq, Serialize)]
#[serde(rename_all = "camelCase", deny_unknown_fields)]
pub struct FindTextRequest {
    pub text: String,
    pub within: SearchScope,
    pub view: EditTextView,
    #[serde(default)]
    pub limit: Option<u32>,
}

/// One search hit; `range` is reusable as a [`TextTarget::Range`].
#[derive(Clone, Debug, Deserialize, Eq, PartialEq, Serialize)]
#[serde(rename_all = "camelCase")]
pub struct TextMatch {
    pub text: String,
    pub range: TextRange,
}

#[derive(Clone, Debug, Deserialize, Eq, PartialEq, Serialize)]
#[serde(rename_all = "camelCase")]
pub struct FindTextResponse {
    pub version: DocumentVersion,
    pub matches: Vec<TextMatch>,
    /// More matches exist than were returned.
    pub truncated: bool,
}

/// Visible units whose view and raw offsets advance together.
#[derive(Clone, Copy, Debug)]
struct Span {
    view: u32,
    raw: u32,
    len: u32,
    stamped: bool,
    atom: bool,
    /// Whether the atom is a page reference in a link, which edits replace like text.
    linked_number: bool,
}

/// A paragraph mark's properties and whether it carries a revision.
pub(crate) struct Mark {
    pub properties: BTreeMap<String, Any>,
    pub revision: bool,
}

impl Mark {
    fn has(&self, key: &str) -> bool {
        self.properties
            .get(key)
            .is_some_and(|value| !matches!(value, Any::Null | Any::Undefined))
    }

    pub fn property_change(&self) -> bool {
        matches!(self.properties.get(PPR_CHANGE), Some(Any::Array(changes)) if !changes.is_empty())
    }

    pub fn section(&self) -> bool {
        self.has("sectPr") || self.has("sectionBreakType")
    }

    /// The source runs retained for save carry tracked formatting changes.
    fn run_revisions(&self) -> bool {
        let Some(Any::Array(runs)) = self.properties.get("_originalRunBoundaries") else {
            return false;
        };
        runs.iter().any(|run| {
            matches!(run, Any::Map(run) if matches!(
                run.get("propertyChanges"),
                Some(Any::Array(changes)) if !changes.is_empty()
            ))
        })
    }

    pub fn style_id(&self) -> Option<String> {
        match self.properties.get("pStyle") {
            Some(Any::String(value)) => Some(value.to_string()),
            _ => None,
        }
    }

    pub(crate) fn original_style_id(&self) -> Option<String> {
        let Some(Any::Array(changes)) = self.properties.get(PPR_CHANGE) else {
            return self.style_id();
        };
        let Some(Any::Map(first)) = changes.first() else {
            return self.style_id();
        };
        match first.get("previousFormatting") {
            Some(Any::Map(previous)) => {
                match previous.get("pStyle").or_else(|| previous.get("styleId")) {
                    Some(Any::String(value)) => Some(value.to_string()),
                    _ => None,
                }
            }
            _ => self.style_id(),
        }
    }
}

/// One paragraph of a story projection.
pub(crate) struct ParagraphView {
    pub para_id: String,
    pub style_id: Option<String>,
    pub text: String,
    pub atoms: Vec<TextAtom>,
    spans: Vec<Span>,
    /// Raw intervals of inline units carrying revisions, visible or hidden.
    stamped: Vec<(u32, u32)>,
    suggested_formatting: Vec<(u32, u32)>,
    /// Story index after the previous paragraph mark.
    pub start: u32,
    /// Story index of the first inline unit, after any leading block embeds.
    pub node_start: u32,
    /// Story index of this paragraph's mark.
    pub pilcrow: u32,
    pub mark: Mark,
    /// Its runs carry tracked formatting changes that editing its text would drop.
    pub run_revisions: bool,
    /// Embeds in the inline region, visible or hidden, with their kind.
    pub embeds: Vec<(String, Option<MapRef>)>,
    /// The digits that page references in links show, with the projected offset of each.
    linked_numbers: Vec<(u32, String)>,
}

impl ParagraphView {
    pub fn len(&self) -> u32 {
        self.spans.last().map_or(0, |span| span.view + span.len)
    }

    /// Raw intervals of the visible units in `range`, in order.
    pub(crate) fn raw_ranges(&self, range: Range<u32>) -> impl Iterator<Item = Range<u32>> + '_ {
        let first = self
            .spans
            .partition_point(|span| span.view + span.len <= range.start);
        self.spans[first..]
            .iter()
            .take_while(move |span| span.view < range.end)
            .map(move |span| {
                let start = range.start.max(span.view) - span.view;
                let end = range.end.min(span.view + span.len) - span.view;
                span.raw + start..span.raw + end
            })
    }

    /// Raw index of the visible unit at `offset`, or the paragraph mark at the end.
    pub fn raw_at(&self, offset: u32) -> u32 {
        self.spans
            .get(
                self.spans
                    .partition_point(|span| span.view + span.len <= offset),
            )
            .map_or(self.pilcrow, |span| span.raw + (offset - span.view))
    }

    /// Raw index after the visible unit before `offset`, or the inline start at zero.
    pub fn raw_after(&self, offset: u32) -> u32 {
        if offset == 0 {
            return self.node_start;
        }
        self.spans
            .get(
                self.spans
                    .partition_point(|span| span.view + span.len < offset),
            )
            .map_or(self.pilcrow, |span| span.raw + (offset - span.view))
    }

    /// Projected offset of raw story index `raw`, clamped into this paragraph.
    pub fn offset_of_raw(&self, raw: u32) -> u32 {
        match self.spans.partition_point(|span| span.raw <= raw) {
            0 => 0,
            after => {
                let span = &self.spans[after - 1];
                span.view + (raw - span.raw).min(span.len)
            }
        }
    }

    /// Whether `offset` falls between Unicode scalar values of the projected text.
    pub fn is_scalar_boundary(&self, offset: u32) -> bool {
        let mut position = 0u32;
        for ch in self.text.chars() {
            if position >= offset {
                return position == offset;
            }
            position += ch.len_utf16() as u32;
        }
        position == offset
    }

    pub fn has_atom_in(&self, start: u32, end: u32) -> bool {
        self.spans.iter().any(|span| {
            span.atom && !span.linked_number && span.view < end && start < span.view + span.len
        })
    }

    pub fn has_stamped_in(&self, start: u32, end: u32) -> bool {
        self.spans
            .iter()
            .any(|span| span.stamped && span.view < end && start < span.view + span.len)
    }

    pub fn has_suggested_formatting_in(&self, start: u32, end: u32) -> bool {
        start < end
            && self.raw_ranges(start..end).any(|range| {
                self.suggested_formatting
                    .iter()
                    .any(|(start, end)| *start < range.end && range.start < *end)
            })
    }

    pub fn has_suggested_formatting(&self) -> bool {
        !self.suggested_formatting.is_empty()
    }

    pub fn has_revisions(&self) -> bool {
        !self.stamped.is_empty()
            || self.mark.revision
            || self.mark.property_change()
            || self.run_revisions
    }

    /// Whether the raw unit at `raw` carries a revision.
    pub fn stamped_at(&self, raw: u32) -> bool {
        self.stamped
            .iter()
            .any(|(start, end)| *start <= raw && raw < *end)
    }

    pub fn slice(&self, start: u32, end: u32) -> String {
        let mut out = String::new();
        let mut position = 0u32;
        for ch in self.text.chars() {
            if position >= end {
                break;
            }
            if position >= start {
                out.push(ch);
            }
            position += ch.len_utf16() as u32;
        }
        out
    }

    fn record(&self, story: &str) -> ParagraphText {
        ParagraphText {
            story: story.to_owned(),
            para_id: self.para_id.clone(),
            text: self.text.clone(),
            style_id: self.style_id.clone(),
            outline_level: None,
            list: None,
            atoms: self.atoms.clone(),
        }
    }

    /// [`Self::slice`] with the page numbers in links read as their digits.
    fn slice_with_linked_numbers(&self, start: u32, end: u32) -> String {
        let text = self.slice(start, end);
        let first = self
            .linked_numbers
            .partition_point(|(offset, _)| *offset < start);
        let mut numbers = self.linked_numbers[first..].iter().peekable();
        if numbers.peek().is_none() {
            return text;
        }
        let mut position = start;
        let mut out = String::with_capacity(text.len());
        for ch in text.chars() {
            match numbers.next_if(|(offset, _)| *offset == position) {
                Some((_, number)) => out.push_str(number),
                None => out.push(ch),
            }
            position += ch.len_utf16() as u32;
        }
        out
    }

    fn occurs_with_linked_numbers(&self, needle: &str) -> bool {
        !self.linked_numbers.is_empty()
            && self
                .slice_with_linked_numbers(0, self.len())
                .contains(needle)
    }

    fn occurrences<'a>(&'a self, needle: &'a str) -> Occurrences<'a> {
        Occurrences {
            text: &self.text,
            needle,
            needle_units: utf16_len(needle),
            byte: 0,
            units: 0,
        }
    }
}

/// Overlapping matches of a needle, found lazily with UTF-16 offsets kept incrementally.
struct Occurrences<'a> {
    text: &'a str,
    needle: &'a str,
    needle_units: u32,
    byte: usize,
    units: u32,
}

impl Iterator for Occurrences<'_> {
    type Item = (u32, u32);

    fn next(&mut self) -> Option<Self::Item> {
        let found = self.byte + self.text.get(self.byte..)?.find(self.needle)?;
        self.units += utf16_len(&self.text[self.byte..found]);
        let start = self.units;
        let first = self.text[found..].chars().next()?;
        self.byte = found + first.len_utf8();
        self.units += first.len_utf16() as u32;
        Some((start, start + self.needle_units))
    }
}

fn atom_kind(kind: &str) -> AtomKind {
    match kind {
        "break" => AtomKind::LineBreak,
        "image" => AtomKind::Image,
        "sdt" => AtomKind::ContentControl,
        "noteRef" => AtomKind::NoteReference,
        "field" => AtomKind::Field,
        _ => AtomKind::Other,
    }
}

fn visible(view: EditTextView, ins: bool, del: bool) -> bool {
    match view {
        EditTextView::Accepted => !del,
        EditTextView::Original => !ins,
    }
}

/// One story's paragraphs in one view.
pub(crate) struct StoryView {
    pub story: String,
    pub view: EditTextView,
    pub paragraphs: Vec<ParagraphView>,
}

pub(crate) enum Lookup {
    Missing,
    One(usize),
    Many,
}

struct ParagraphBuilder {
    text: String,
    atoms: Vec<TextAtom>,
    spans: Vec<Span>,
    stamped: Vec<(u32, u32)>,
    suggested_formatting: Vec<(u32, u32)>,
    embeds: Vec<(String, Option<MapRef>)>,
    linked_numbers: Vec<(u32, String)>,
    start: u32,
    node_start: u32,
    view_len: u32,
}

impl ParagraphBuilder {
    fn new(start: u32) -> Self {
        Self {
            text: String::new(),
            atoms: Vec::new(),
            spans: Vec::new(),
            stamped: Vec::new(),
            suggested_formatting: Vec::new(),
            embeds: Vec::new(),
            linked_numbers: Vec::new(),
            start,
            node_start: start,
            view_len: 0,
        }
    }

    fn push(&mut self, raw: u32, len: u32, stamped: bool, atom: bool) {
        match self.spans.last_mut() {
            Some(span)
                if !atom
                    && !span.atom
                    && span.stamped == stamped
                    && span.view + span.len == self.view_len
                    && span.raw + span.len == raw =>
            {
                span.len += len;
            }
            _ => self.spans.push(Span {
                view: self.view_len,
                raw,
                len,
                stamped,
                atom,
                linked_number: false,
            }),
        }
        self.view_len += len;
    }

    fn stamp(&mut self, start: u32, end: u32) {
        match self.stamped.last_mut() {
            Some(last) if last.1 == start => last.1 = end,
            _ => self.stamped.push((start, end)),
        }
    }
}

#[derive(Default)]
pub(crate) struct StoryReadProjection {
    pub joined_pilcrows: HashSet<u32>,
    pub removed_tables: HashSet<u32>,
}

pub(crate) fn story_read_projection<T: ReadTxn>(
    txn: &T,
    chunks: &[crate::ops::Chunk],
    view: EditTextView,
) -> StoryReadProjection {
    let (attribute, property) = match view {
        EditTextView::Accepted => (DEL, PPR_DEL),
        EditTextView::Original => (INS, PPR_INS),
    };
    let removed_tables: HashSet<u32> = chunks
        .iter()
        .filter(|chunk| {
            matches!(&chunk.kind, ChunkKind::Embed(Some(map))
                if map_string(map, txn, KIND_KEY).as_deref() == Some("table")
                    && crate::ops::table::table_removed_in_view(
                        map, txn, view == EditTextView::Accepted))
        })
        .map(|chunk| chunk.start)
        .collect();
    let removes: Vec<bool> = chunks
        .iter()
        .map(|chunk| {
            removed_tables.contains(&chunk.start)
                || chunk.attr_active(attribute)
                || matches!(&chunk.kind, ChunkKind::Pilcrow(map)
            if matches!(map.get(txn, property), Some(Out::Any(value)) if value != Any::Null))
        })
        .collect();
    let final_pilcrow = chunks
        .iter()
        .rposition(|chunk| matches!(chunk.kind, ChunkKind::Pilcrow(_)));
    let mut content = false;
    let content_before: Vec<bool> = chunks
        .iter()
        .enumerate()
        .map(|(slot, chunk)| {
            let before = content;
            if Some(slot) == final_pilcrow || !removes[slot] {
                content =
                    !matches!(chunk.kind, ChunkKind::Pilcrow(_)) && !chunk.is_block_embed(txn);
            }
            before
        })
        .collect();
    let mut joined = HashSet::new();
    let mut next_block = false;
    for (slot, chunk) in chunks.iter().enumerate().rev() {
        if matches!(chunk.kind, ChunkKind::Pilcrow(_)) {
            if removes[slot] && Some(slot) != final_pilcrow && !(next_block && content_before[slot])
            {
                joined.insert(chunk.start);
                continue;
            }
            next_block = false;
        } else if !removes[slot] {
            next_block = chunk.block_revisions(txn).is_some();
        }
    }
    StoryReadProjection {
        joined_pilcrows: joined,
        removed_tables,
    }
}

impl StoryView {
    pub fn build<T: ReadTxn>(
        doc: &EditingDoc,
        txn: &T,
        story_id: &str,
        view: EditTextView,
    ) -> Option<Self> {
        Self::build_within(doc, txn, story_id, view, u32::MAX).map(|(view, _)| view)
    }

    /// The paragraphs of `story_id` that end within its first `limit` units, and whether they
    /// are all of it. Nothing past the last of them is copied.
    pub fn build_within<T: ReadTxn>(
        doc: &EditingDoc,
        txn: &T,
        story_id: &str,
        view: EditTextView,
        limit: u32,
    ) -> Option<(Self, bool)> {
        let story = match story_ref(txn, story_id) {
            Ok(story) => story,
            Err(crate::EditError::CellHasNoStory(_)) => {
                let cell = crate::empty_cells::EmptyCell::new(story_id);
                let scratch = cell.doc().yrs_doc().transact();
                return Self::build_within(cell.doc(), &scratch, story_id, view, limit);
            }
            Err(_) => return None,
        };
        let chunks = doc.chunk_snapshot(story_id, &story, txn);
        Self::from_chunks(doc, txn, story_id, view, limit, &chunks, false)
    }

    fn from_chunks<T: ReadTxn>(
        doc: &EditingDoc,
        txn: &T,
        story_id: &str,
        view: EditTextView,
        limit: u32,
        chunks: &[crate::ops::Chunk],
        project: bool,
    ) -> Option<(Self, bool)> {
        let projection = if project {
            story_read_projection(txn, chunks, view)
        } else {
            StoryReadProjection::default()
        };
        let project = project && !projection.joined_pilcrows.is_empty();
        let source = doc.source_metadata();
        let mut paragraphs = Vec::new();
        let mut current = ParagraphBuilder::new(0);
        let mut complete = true;
        for chunk in chunks.iter() {
            if chunk.end() > limit {
                complete = false;
                break;
            }
            if projection.removed_tables.contains(&chunk.start) {
                if current.node_start == chunk.start {
                    current.node_start = chunk.end();
                }
                continue;
            }
            let ins = chunk.attr_active(INS);
            let del = chunk.attr_active(DEL);
            let stamped = ins || del;
            match &chunk.kind {
                ChunkKind::Pilcrow(map) => {
                    if projection.joined_pilcrows.contains(&chunk.start) {
                        if current.node_start == chunk.start {
                            current.node_start = chunk.end();
                        }
                        continue;
                    }
                    let (para_id, properties) = capture_pilcrow(map, txn);
                    let properties: BTreeMap<String, Any> = properties.into_iter().collect();
                    let revision = ins
                        || del
                        || [PPR_INS, PPR_DEL].into_iter().any(|key| {
                            properties
                                .get(key)
                                .is_some_and(|value| !matches!(value, Any::Null | Any::Undefined))
                        });
                    let mark = Mark {
                        properties,
                        revision,
                    };
                    let style_id = match view {
                        EditTextView::Accepted => mark.style_id(),
                        EditTextView::Original => mark.original_style_id(),
                    };
                    let built = std::mem::replace(&mut current, ParagraphBuilder::new(chunk.end()));
                    let run_revisions = mark.run_revisions()
                        || source
                            .as_ref()
                            .is_some_and(|source| source.run_revision(story_id, &para_id));
                    paragraphs.push(ParagraphView {
                        para_id,
                        style_id,
                        text: built.text,
                        atoms: built.atoms,
                        spans: built.spans,
                        stamped: built.stamped,
                        suggested_formatting: built.suggested_formatting,
                        start: built.start,
                        node_start: built.node_start,
                        pilcrow: chunk.start,
                        mark,
                        run_revisions,
                        embeds: built.embeds,
                        linked_numbers: built.linked_numbers,
                    });
                }
                ChunkKind::Text(text) => {
                    if chunk.attr_active(RPR_CHANGE) {
                        current
                            .suggested_formatting
                            .push((chunk.start, chunk.end()));
                    }
                    if stamped {
                        current.stamp(chunk.start, chunk.end());
                    }
                    if visible(view, ins, del) {
                        current.text.push_str(text);
                        current.push(chunk.start, chunk.len, stamped, false);
                    }
                }
                ChunkKind::Embed(map) => {
                    let kind = map
                        .as_ref()
                        .and_then(|map| map_string(map, txn, KIND_KEY))
                        .unwrap_or_default();
                    if (chunk.start == current.node_start || (project && current.view_len == 0))
                        && is_block_embed(&kind)
                    {
                        current.node_start = chunk.end();
                        continue;
                    }
                    current.embeds.push((kind.clone(), map.clone()));
                    if chunk.attr_active(RPR_CHANGE) {
                        current
                            .suggested_formatting
                            .push((chunk.start, chunk.end()));
                    }
                    if stamped {
                        current.stamp(chunk.start, chunk.end());
                    }
                    if visible(view, ins, del) {
                        current.atoms.push(TextAtom {
                            offset: current.view_len,
                            kind: atom_kind(&kind),
                            drawing: drawing_properties(&kind, map.as_ref(), txn),
                            drawings: control_drawings(&kind, map.as_ref(), txn, view),
                        });
                        if let Some(number) = chunk.linked_number(txn) {
                            current.linked_numbers.push((current.view_len, number));
                        }
                        current.text.push('\u{FFFC}');
                        current.push(chunk.start, 1, stamped, true);
                        if let Some(span) = current.spans.last_mut() {
                            span.linked_number = chunk.is_run_text(txn);
                        }
                    }
                }
            }
        }
        Some((
            Self {
                story: story_id.to_owned(),
                view,
                paragraphs,
            },
            complete,
        ))
    }

    pub fn lookup(&self, para_id: &str) -> Lookup {
        let mut found = self
            .paragraphs
            .iter()
            .enumerate()
            .filter(|(_, paragraph)| paragraph.para_id == para_id)
            .map(|(index, _)| index);
        match (found.next(), found.next()) {
            (None, _) => Lookup::Missing,
            (Some(index), None) => Lookup::One(index),
            _ => Lookup::Many,
        }
    }

    /// A paragraph whose boundaries a pending paragraph-mark revision moves.
    pub fn structurally_revised(&self, index: usize) -> bool {
        self.paragraphs[index].mark.revision
            || index
                .checked_sub(1)
                .is_some_and(|previous| self.paragraphs[previous].mark.revision)
    }

    /// The final-state position of story index `raw`, clamped into the nearest paragraph.
    pub fn position_of_raw(&self, raw: u32) -> Option<TextPosition> {
        let paragraph = self
            .paragraphs
            .get(
                self.paragraphs
                    .partition_point(|paragraph| paragraph.pilcrow < raw),
            )
            .or_else(|| self.paragraphs.last())?;
        Some(TextPosition {
            para_id: paragraph.para_id.clone(),
            offset: paragraph.offset_of_raw(raw.min(paragraph.pilcrow)),
        })
    }

    pub fn range_of_raw(&self, start: u32, end: u32) -> Option<TextRange> {
        Some(TextRange {
            story: self.story.clone(),
            start: self.position_of_raw(start)?,
            end: self.position_of_raw(end)?,
            view: self.view,
        })
    }
}

/// Story projections for one transaction, built on first use.
pub(crate) struct Views<'a, T: ReadTxn> {
    doc: &'a EditingDoc,
    txn: &'a T,
    epoch: Option<u64>,
    fresh: bool,
    cache: HashMap<(String, EditTextView), Option<Arc<StoryView>>>,
    ownership: Option<Rc<Ownership>>,
    controls: Option<Rc<Inventory>>,
}

/// A resolved text selection in one paragraph of one view.
#[derive(Clone)]
pub(crate) struct Selection {
    pub view: Arc<StoryView>,
    pub paragraph: usize,
    pub start: u32,
    pub end: u32,
}

impl Selection {
    pub fn paragraph(&self) -> &ParagraphView {
        &self.view.paragraphs[self.paragraph]
    }

    pub fn text(&self) -> String {
        self.paragraph().slice(self.start, self.end)
    }

    pub fn range(&self) -> TextRange {
        let para_id = self.paragraph().para_id.clone();
        TextRange {
            story: self.view.story.clone(),
            start: TextPosition {
                para_id: para_id.clone(),
                offset: self.start,
            },
            end: TextPosition {
                para_id,
                offset: self.end,
            },
            view: self.view.view,
        }
    }
}

fn paragraph_target(target: &ParagraphTarget) -> EditTarget {
    EditTarget::Paragraph(target.clone())
}

fn story_view_key(story: &str, view: EditTextView) -> String {
    let view = match view {
        EditTextView::Accepted => 'a',
        EditTextView::Original => 'o',
    };
    format!("{view}\0{story}")
}

impl<'a, 'doc> Views<'a, yrs::Transaction<'doc>> {
    /// Shares projections of this committed transaction's epoch inside a shared-read scope.
    pub fn committed(doc: &'a EditingDoc, txn: &'a yrs::Transaction<'doc>) -> Self {
        let mut views = Self::new(doc, txn);
        // The read transaction is already open, so no commit can land while it is held.
        if doc.shared_read_depth.load(Ordering::Relaxed) > 0 {
            views.epoch = Some(doc.epoch.load(Ordering::Relaxed));
        }
        views
    }
}

impl<'a, 'doc> Views<'a, yrs::TransactionMut<'doc>> {
    pub fn uncommitted(doc: &'a EditingDoc, txn: &'a yrs::TransactionMut<'doc>) -> Self {
        let mut views = Self::new(doc, txn);
        views.fresh = true;
        views
    }
}

impl<'a, T: ReadTxn> Views<'a, T> {
    pub fn new(doc: &'a EditingDoc, txn: &'a T) -> Self {
        Self {
            doc,
            txn,
            epoch: None,
            fresh: false,
            cache: HashMap::new(),
            ownership: None,
            controls: None,
        }
    }

    pub fn doc(&self) -> &'a EditingDoc {
        self.doc
    }

    pub fn txn(&self) -> &'a T {
        self.txn
    }

    pub fn story(&mut self, story: &str, view: EditTextView) -> Option<Arc<StoryView>> {
        let (doc, txn, epoch, fresh) = (self.doc, self.txn, self.epoch, self.fresh);
        self.cache
            .entry((story.to_owned(), view))
            .or_insert_with(|| {
                if fresh {
                    let Some(text) = crate::story_text(txn, story) else {
                        return StoryView::build(doc, txn, story, view).map(Arc::new);
                    };
                    let chunks = crate::ops::snapshot(&text, txn);
                    StoryView::from_chunks(doc, txn, story, view, u32::MAX, &chunks, false)
                        .map(|(view, _)| Arc::new(view))
                } else if let Some(epoch) = epoch {
                    let key = story_view_key(story, view);
                    let mut cache = doc.story_views.lock().unwrap();
                    if let Some(built) = cache.get(&key, epoch) {
                        return Some(built);
                    }
                    let built = Arc::new(StoryView::build(doc, txn, story, view)?);
                    if doc.shared_read_depth.load(Ordering::Relaxed) > 0 {
                        cache.insert(&key, epoch, Arc::clone(&built));
                    }
                    Some(built)
                } else {
                    StoryView::build(doc, txn, story, view).map(Arc::new)
                }
            })
            .clone()
    }

    #[cfg(test)]
    pub fn built(&self, story: &str, view: EditTextView) -> bool {
        self.cache.contains_key(&(story.to_owned(), view))
    }

    /// The story's projection when it is built or has at most `limit` units, else the
    /// uncached prefix [`StoryView::build_within`] reads, with whether it is complete.
    pub fn story_within(
        &mut self,
        story: &str,
        view: EditTextView,
        limit: u32,
    ) -> Option<(Arc<StoryView>, bool)> {
        let cached = self.cache.contains_key(&(story.to_owned(), view))
            || self.epoch.is_some_and(|epoch| {
                self.doc
                    .story_views
                    .lock()
                    .unwrap()
                    .get(&story_view_key(story, view), epoch)
                    .is_some()
            });
        let Some(text) = crate::story_text(self.txn, story) else {
            return self.story(story, view).map(|built| (built, true));
        };
        let units = yrs::Text::len(&text, self.txn);
        if self.fresh {
            let chunks = crate::ops::snapshot(&text, self.txn);
            return StoryView::from_chunks(self.doc, self.txn, story, view, limit, &chunks, false)
                .map(|(view, complete)| (Arc::new(view), complete));
        }
        if cached || units <= limit {
            return self.story(story, view).map(|built| (built, true));
        }
        StoryView::build_within(self.doc, self.txn, story, view, limit)
            .map(|(built, complete)| (Arc::new(built), complete))
    }

    pub fn ownership(&mut self) -> Rc<Ownership> {
        let (doc, txn) = (self.doc, self.txn);
        Rc::clone(
            self.ownership
                .get_or_insert_with(|| Rc::new(Ownership::build(doc, txn))),
        )
    }

    /// Every content control of this state, read once.
    pub fn controls(&mut self) -> Result<Rc<Inventory>, EditFailure> {
        if let Some(controls) = &self.controls {
            return Ok(Rc::clone(controls));
        }
        let inventory = Rc::new(
            Inventory::build(self.doc, self.txn)
                .map_err(|export| failure(EditFailureCode::LimitExceeded, export.message, None))?,
        );
        self.controls = Some(Rc::clone(&inventory));
        Ok(inventory)
    }

    pub fn paragraph(
        &mut self,
        target: &ParagraphTarget,
        view: EditTextView,
    ) -> Result<(Arc<StoryView>, usize), EditFailure> {
        let Some(story) = self.story(&target.story, view) else {
            return Err(failure(
                EditFailureCode::MissingTarget,
                format!("story {:?} was not found", target.story),
                Some(paragraph_target(target)),
            ));
        };
        match story.lookup(&target.para_id) {
            Lookup::One(index) => Ok((story, index)),
            Lookup::Missing => Err(failure(
                EditFailureCode::MissingTarget,
                format!(
                    "paragraph {:?} was not found in story {:?}",
                    target.para_id, target.story
                ),
                Some(paragraph_target(target)),
            )),
            Lookup::Many => Err(failure(
                EditFailureCode::AmbiguousTarget,
                format!(
                    "paragraph id {:?} occurs more than once in story {:?}",
                    target.para_id, target.story
                ),
                Some(paragraph_target(target)),
            )),
        }
    }

    /// Resolves `target` against this state; the selection is always inside one paragraph.
    pub fn text(&mut self, target: &TextTarget) -> Result<Selection, EditFailure> {
        let described = || Some(EditTarget::from(target.clone()));
        match target {
            TextTarget::Paragraph(paragraph) => {
                let (view, index) = self.paragraph(paragraph, EditTextView::Accepted)?;
                let end = view.paragraphs[index].len();
                Ok(Selection {
                    view,
                    paragraph: index,
                    start: 0,
                    end,
                })
            }
            TextTarget::Range(range) => {
                if range.start.para_id != range.end.para_id {
                    return Err(failure(
                        EditFailureCode::Unsupported,
                        "a text range must start and end in one paragraph".to_owned(),
                        described(),
                    ));
                }
                let (view, index) = self.paragraph(
                    &ParagraphTarget {
                        story: range.story.clone(),
                        para_id: range.start.para_id.clone(),
                    },
                    range.view,
                )?;
                let paragraph = &view.paragraphs[index];
                let (start, end) = (range.start.offset, range.end.offset);
                if end < start {
                    return Err(failure(
                        EditFailureCode::InvalidStep,
                        format!("range end {end} precedes its start {start}"),
                        described(),
                    ));
                }
                if end > paragraph.len() {
                    return Err(failure(
                        EditFailureCode::InvalidStep,
                        format!(
                            "offset {end} exceeds the paragraph length {}",
                            paragraph.len()
                        ),
                        described(),
                    ));
                }
                if !paragraph.is_scalar_boundary(start) || !paragraph.is_scalar_boundary(end) {
                    return Err(failure(
                        EditFailureCode::InvalidStep,
                        "range offsets must not split a surrogate pair".to_owned(),
                        described(),
                    ));
                }
                Ok(Selection {
                    view,
                    paragraph: index,
                    start,
                    end,
                })
            }
            TextTarget::Search { text, within, view } => {
                if text.is_empty() {
                    return Err(failure(
                        EditFailureCode::InvalidStep,
                        "search text must not be empty".to_owned(),
                        described(),
                    ));
                }
                let (story, candidates) = self.scope(within, *view)?;
                if let Some(index) = candidates
                    .iter()
                    .copied()
                    .find(|index| story.structurally_revised(*index))
                {
                    return Err(failure(
                        EditFailureCode::TrackedRevisionConflict,
                        format!(
                            "paragraph {:?} has a pending paragraph-mark revision",
                            story.paragraphs[index].para_id
                        ),
                        described(),
                    ));
                }
                let mut hits = candidates.iter().flat_map(|&index| {
                    story.paragraphs[index]
                        .occurrences(text)
                        .map(move |(start, end)| (index, start, end))
                });
                let Some((paragraph, start, end)) = hits.next() else {
                    let message = if candidates
                        .iter()
                        .any(|index| story.paragraphs[*index].occurs_with_linked_numbers(text))
                    {
                        format!(
                            "search text {text:?} reaches into a linked page number, which is one field: target it by its offsets"
                        )
                    } else {
                        format!("search text {text:?} was not found")
                    };
                    return Err(failure(
                        EditFailureCode::MissingTarget,
                        message,
                        described(),
                    ));
                };
                if hits.next().is_some() {
                    return Err(failure(
                        EditFailureCode::AmbiguousTarget,
                        format!("search text {text:?} occurs more than once"),
                        described(),
                    ));
                }
                drop(hits);
                if !matches!(
                    story.lookup(&story.paragraphs[paragraph].para_id),
                    Lookup::One(_)
                ) {
                    return Err(failure(
                        EditFailureCode::AmbiguousTarget,
                        format!(
                            "paragraph id {:?} occurs more than once in story {:?}",
                            story.paragraphs[paragraph].para_id, story.story
                        ),
                        described(),
                    ));
                }
                Ok(Selection {
                    view: story,
                    paragraph,
                    start,
                    end,
                })
            }
        }
    }

    fn read_story(&mut self, story: &str, view: EditTextView) -> Option<Arc<StoryView>> {
        let built = self.story(story, view)?;
        if !built
            .paragraphs
            .iter()
            .any(|paragraph| paragraph.mark.revision)
        {
            return Some(built);
        }
        let text = story_ref(self.txn, story).ok()?;
        let chunks = if self.fresh {
            Arc::new(crate::ops::snapshot(&text, self.txn))
        } else {
            self.doc.chunk_snapshot(story, &text, self.txn)
        };
        StoryView::from_chunks(self.doc, self.txn, story, view, u32::MAX, &chunks, true)
            .map(|(story, _)| Arc::new(story))
    }

    fn read_paragraph(&mut self, story: &StoryView, para_id: &str) -> Result<usize, EditFailure> {
        let target = ParagraphTarget {
            story: story.story.clone(),
            para_id: para_id.to_owned(),
        };
        self.paragraph(&target, story.view)?;
        match story.lookup(para_id) {
            Lookup::One(index) => Ok(index),
            _ => Err(failure(
                EditFailureCode::MissingTarget,
                format!(
                    "paragraph {para_id:?} joins the following paragraph in the {:?} view",
                    story.view
                ),
                Some(EditTarget::Paragraph(target)),
            )),
        }
    }

    fn scope(
        &mut self,
        within: &SearchScope,
        view: EditTextView,
    ) -> Result<(Arc<StoryView>, Vec<usize>), EditFailure> {
        match within {
            SearchScope::Story { story } => {
                let Some(projection) = self.story(story, view) else {
                    return Err(failure(
                        EditFailureCode::MissingTarget,
                        format!("story {story:?} was not found"),
                        None,
                    ));
                };
                let indices = (0..projection.paragraphs.len()).collect();
                Ok((projection, indices))
            }
            SearchScope::Paragraph(paragraph) => {
                let (projection, index) = self.paragraph(paragraph, view)?;
                Ok((projection, vec![index]))
            }
        }
    }

    /// Fails when a control owning `story` locks its content or a tracked structure owns it.
    pub fn check_story_writable(
        &mut self,
        story: &str,
        target: &EditTarget,
    ) -> Result<(), EditFailure> {
        self.check_story(story, target, false)
    }

    /// Like [`Self::check_story_writable`], for setting the value of a control in `story`: a
    /// group control's content lock protects the content around the controls it holds, not
    /// their values.
    pub fn check_story_settable(
        &mut self,
        story: &str,
        target: &EditTarget,
    ) -> Result<(), EditFailure> {
        self.check_story(story, target, true)
    }

    fn check_story(
        &mut self,
        story: &str,
        target: &EditTarget,
        within_groups: bool,
    ) -> Result<(), EditFailure> {
        if crate::empty_cells::is_empty_cell(self.txn, story) {
            return Err(cell_has_no_story(story, Some(target.clone())));
        }
        let ownership = self.ownership();
        let chain = ownership
            .chain(story)
            .map_err(|(code, message)| failure(code, message, Some(target.clone())))?;
        if chain
            .iter()
            .any(|owner| owner.content_locked() && !(within_groups && owner.group))
        {
            return Err(failure(
                EditFailureCode::LockedTarget,
                format!("story {story:?} is inside a content-locked control"),
                Some(target.clone()),
            ));
        }
        if chain.iter().any(|owner| owner.revision) {
            return Err(failure(
                EditFailureCode::TrackedRevisionConflict,
                format!("story {story:?} belongs to a tracked table or control revision"),
                Some(target.clone()),
            ));
        }
        Ok(())
    }

    fn check_story_readable(&mut self, story: &str) -> Result<(), EditFailure> {
        let ownership = self.ownership();
        let chain = ownership
            .chain(story)
            .map_err(|(code, message)| failure(code, message, None))?;
        if chain.iter().any(|owner| owner.revision) {
            return Err(failure(
                EditFailureCode::Unsupported,
                format!("story {story:?} belongs to a tracked table or control revision"),
                None,
            ));
        }
        Ok(())
    }
}

/// What one read has returned so far, against its limits.
#[derive(Clone, Copy)]
struct ReadBudget {
    paragraphs: usize,
    text_units: usize,
    max_paragraphs: usize,
    max_text_units: usize,
}

impl Default for ReadBudget {
    fn default() -> Self {
        Self::limited(READ_PARAGRAPH_LIMIT, READ_TEXT_LIMIT)
    }
}

impl ReadBudget {
    fn limited(max_paragraphs: usize, max_text_units: usize) -> Self {
        Self {
            paragraphs: 0,
            text_units: 0,
            max_paragraphs,
            max_text_units,
        }
    }
}

fn read_story<T: ReadTxn>(
    views: &mut Views<'_, T>,
    story_id: &str,
    para_ids: Option<&[String]>,
    view: EditTextView,
    budget: &mut ReadBudget,
) -> Result<Vec<ParagraphText>, EditFailure> {
    let Some(story) = views.read_story(story_id, view) else {
        return Err(failure(
            EditFailureCode::MissingTarget,
            format!("story {story_id:?} was not found"),
            None,
        ));
    };
    views.check_story_readable(story_id)?;
    let indices: Vec<usize> = match para_ids {
        None => (0..story.paragraphs.len()).collect(),
        Some(ids) => {
            let mut indices = Vec::with_capacity(ids.len());
            for para_id in ids {
                let target = ParagraphTarget {
                    story: story_id.to_owned(),
                    para_id: para_id.clone(),
                };
                let index = views.read_paragraph(&story, &target.para_id)?;
                indices.push(index);
            }
            indices.sort_unstable();
            indices.dedup();
            indices
        }
    };
    budget.paragraphs += indices.len();
    if budget.paragraphs > budget.max_paragraphs {
        return Err(failure(
            EditFailureCode::LimitExceeded,
            format!("a read returns at most {READ_PARAGRAPH_LIMIT} paragraphs"),
            None,
        ));
    }
    let ownership = views.ownership();
    let chain = ownership
        .chain(story_id)
        .map_err(|(code, message)| failure(code, message, None))?;
    let root = chain.last().map_or(story_id, |owner| owner.parent.as_str());
    let facts = views.doc().root_paragraph_facts(views.txn(), root, view);
    let mut paragraphs = Vec::with_capacity(indices.len());
    for index in indices {
        let paragraph = &story.paragraphs[index];
        budget.text_units += paragraph.len() as usize;
        if budget.text_units > budget.max_text_units {
            return Err(failure(
                EditFailureCode::LimitExceeded,
                format!("a read returns at most {READ_TEXT_LIMIT} UTF-16 units of text"),
                None,
            ));
        }
        let mut record = paragraph.record(story_id);
        if let Some(facts) = facts.get(&(story_id.to_owned(), paragraph.para_id.clone())) {
            record.outline_level = facts.outline_level;
            record.list = facts.list.clone();
        }
        paragraphs.push(record);
    }
    Ok(paragraphs)
}

impl EditingDoc {
    fn read_scope<R>(
        &self,
        read: impl FnOnce(&mut Views<'_, yrs::Transaction<'_>>) -> Result<R, EditFailure>,
    ) -> Result<(DocumentVersion, R), EditRefusal> {
        let version = self.version();
        let txn = self.yrs_doc().transact();
        let mut views = Views::committed(self, &txn);
        match read(&mut views) {
            Ok(result) => Ok((version, result)),
            Err(failure) => Err(refusal(version, failure)),
        }
    }

    /// Paragraph texts in one view, with the version they were read at.
    pub fn read_paragraphs(
        &self,
        request: &ReadParagraphsRequest,
    ) -> Result<ReadParagraphsResponse, EditRefusal> {
        let story_id = request.story.as_deref().unwrap_or("body");
        let (version, paragraphs) = self.read_scope(|views| {
            // Hosts read no paragraphs of the body to get the version, on every document read.
            if story_id == "body"
                && request.para_ids.as_ref().is_some_and(Vec::is_empty)
                && story_ref(views.txn(), story_id).is_ok()
            {
                return Ok(Vec::new());
            }
            read_story(
                views,
                story_id,
                request.para_ids.as_deref(),
                request.view,
                &mut ReadBudget::default(),
            )
        })?;
        Ok(ReadParagraphsResponse {
            version,
            view: request.view,
            paragraphs,
        })
    }

    /// Paragraph texts of the selected stories in one view and one read; a story that cannot be
    /// read reports its failure, and the read stops at its limits with `truncated`.
    pub fn read_stories(
        &self,
        request: &ReadStoriesRequest,
    ) -> Result<ReadStoriesResponse, EditRefusal> {
        self.read_stories_within(request, ReadBudget::default())
    }

    fn read_stories_within(
        &self,
        request: &ReadStoriesRequest,
        mut budget: ReadBudget,
    ) -> Result<ReadStoriesResponse, EditRefusal> {
        let version = self.version();
        if let Some(expected) = &request.expect_version
            && *expected != version
        {
            return Err(refusal(
                version,
                failure(
                    EditFailureCode::StaleVersion,
                    "the document changed since the expected version was read".to_owned(),
                    None,
                ),
            ));
        }
        let txn = self.yrs_doc().transact();
        let mut views = Views::committed(self, &txn);
        let selected = select_stories(
            &mut views,
            request
                .stories
                .as_ref()
                .unwrap_or(&StorySelection::All(AllStories::All)),
            request.by_root,
        );
        let mut stories = Vec::with_capacity(selected.len());
        let mut truncated = false;
        for story in selected {
            let before = budget;
            match read_story(&mut views, &story, None, request.view, &mut budget) {
                Ok(paragraphs) => stories.push(StoryText::Read { story, paragraphs }),
                Err(mut failure) => {
                    if failure.code == EditFailureCode::LimitExceeded {
                        match read_story(
                            &mut views,
                            &story,
                            None,
                            request.view,
                            &mut ReadBudget::limited(before.max_paragraphs, before.max_text_units),
                        ) {
                            Ok(_) => {
                                truncated = true;
                                break;
                            }
                            Err(retried) => failure = retried,
                        }
                    }
                    budget = before;
                    stories.push(StoryText::Refused { story, failure });
                }
            }
        }
        Ok(ReadStoriesResponse {
            version,
            view: request.view,
            stories,
            truncated,
        })
    }

    /// Exact, case-sensitive, paragraph-local matches; overlapping occurrences count separately.
    pub fn find_text(&self, request: &FindTextRequest) -> Result<FindTextResponse, EditRefusal> {
        let limit = request
            .limit
            .unwrap_or(FIND_DEFAULT_LIMIT)
            .min(FIND_MAX_LIMIT) as usize;
        let (version, (matches, truncated)) = self.read_scope(|views| {
            if request.text.is_empty() {
                return Err(failure(
                    EditFailureCode::InvalidStep,
                    "search text must not be empty".to_owned(),
                    None,
                ));
            }
            let story_id = match &request.within {
                SearchScope::Story { story } => story,
                SearchScope::Paragraph(target) => {
                    views.paragraph(target, request.view)?;
                    &target.story
                }
            };
            let story = views.read_story(story_id, request.view).ok_or_else(|| {
                failure(
                    EditFailureCode::MissingTarget,
                    format!("story {story_id:?} was not found"),
                    None,
                )
            })?;
            let candidates: Vec<usize> = match &request.within {
                SearchScope::Story { .. } => (0..story.paragraphs.len()).collect(),
                SearchScope::Paragraph(target) => {
                    vec![views.read_paragraph(&story, &target.para_id)?]
                }
            };
            views.check_story_readable(&story.story)?;
            let mut matches = Vec::new();
            for index in candidates {
                let paragraph = &story.paragraphs[index];
                for (start, end) in paragraph.occurrences(&request.text) {
                    if matches.len() == limit {
                        return Ok((matches, true));
                    }
                    matches.push(TextMatch {
                        text: request.text.clone(),
                        range: Selection {
                            view: Arc::clone(&story),
                            paragraph: index,
                            start,
                            end,
                        }
                        .range(),
                    });
                }
            }
            Ok((matches, false))
        })?;
        Ok(FindTextResponse {
            version,
            matches,
            truncated,
        })
    }

    /// The story span an annotation over `target` covers, including hidden revision units inside
    /// it; `None` when the target selects no text.
    pub fn resolve_text_span(
        &self,
        target: &TextTarget,
    ) -> Result<Option<StoryRange>, EditRefusal> {
        self.read_scope(|views| {
            let selection = views.text(target)?;
            if selection.view.structurally_revised(selection.paragraph) {
                return Err(failure(
                    EditFailureCode::TrackedRevisionConflict,
                    format!(
                        "paragraph {:?} has a pending paragraph-mark revision",
                        selection.paragraph().para_id
                    ),
                    Some(EditTarget::from(target.clone())),
                ));
            }
            if selection.start == selection.end {
                return Ok(None);
            }
            let paragraph = selection.paragraph();
            Ok(Some(StoryRange::new(
                selection.view.story.clone(),
                paragraph.raw_at(selection.start),
                paragraph.raw_after(selection.end),
            )))
        })
        .map(|(_, span)| span)
    }

    /// Resolves `target` and formats it in one call, as the legacy agent helpers do. Refuses a
    /// target inside a content-locked control; an empty selection changes nothing.
    pub fn format_text_target(
        &self,
        target: &TextTarget,
        delta: &InlineFormatDelta,
    ) -> OpResult<Result<crate::KeptUnchanged, EditRefusal>> {
        if let Err(refusal) = self.refuse_empty_cell(target) {
            return Ok(Err(refusal));
        }
        let span = match self.resolve_text_span(target) {
            Ok(span) => span,
            Err(refusal) => return Ok(Err(refusal)),
        };
        let paragraph = match target {
            TextTarget::Paragraph(paragraph) => Some(paragraph),
            _ => None,
        };
        let story = span
            .as_ref()
            .map(|span| span.story.as_str())
            .or_else(|| paragraph.map(|paragraph| paragraph.story.as_str()));
        if let Some(story) = story
            && let Err(refusal) = self.writable(story, target)
        {
            return Ok(Err(refusal));
        }
        let attrs = delta.to_attrs()?;
        let ctx = EditCtx::local("", "");
        let kept = match span {
            Some(span) => self.format_range_keeping(&ctx, span, delta)?.1,
            None => crate::KeptUnchanged::new(),
        };
        if let Some(paragraph) = paragraph
            && let Some(language) = attrs.get("language")
        {
            self.set_paragraph_language(&ctx, paragraph, language)?;
        }
        Ok(Ok(kept))
    }

    /// Resolves `target` and anchors side-map comment `id` over it in one call.
    pub fn comment_text_target(
        &self,
        target: &TextTarget,
        id: &str,
        author: &str,
        date: &str,
        body: Any,
    ) -> OpResult<Result<(), EditRefusal>> {
        if let Err(refusal) = self.refuse_empty_cell(target) {
            return Ok(Err(refusal));
        }
        let span = match self.resolve_text_span(target) {
            Ok(span) => span,
            Err(refusal) => return Ok(Err(refusal)),
        };
        let Some(span) = span else {
            return Ok(Err(refusal(
                self.version(),
                failure(
                    EditFailureCode::InvalidStep,
                    "a comment target must select text".to_owned(),
                    Some(EditTarget::from(target.clone())),
                ),
            )));
        };
        self.apply_raw_ops(
            &span.story,
            vec![RawOp::SetComment {
                id: id.to_owned(),
                ranges: vec![(span.start, span.end)],
                author: author.to_owned(),
                date: date.to_owned(),
                body,
            }],
            &EditCtx::local(String::new(), String::new()),
        )?;
        Ok(Ok(()))
    }

    /// Refuses a target in a cell that a live table names while its story is missing or removed.
    fn refuse_empty_cell(&self, target: &TextTarget) -> Result<(), EditRefusal> {
        let story = target.story();
        if !crate::empty_cells::is_empty_cell(&self.yrs_doc().transact(), story) {
            return Ok(());
        }
        let target = EditTarget::from(target.clone());
        Err(refusal(
            self.version(),
            cell_has_no_story(story, Some(target)),
        ))
    }

    fn writable(&self, story: &str, target: &TextTarget) -> Result<(), EditRefusal> {
        self.read_scope(|views| {
            views.check_story_writable(story, &EditTarget::from(target.clone()))
        })
        .map(|_| ())
    }

    /// Projected texts around a paragraph-keyed selection: the start paragraph's text, the text
    /// before and after the selection, and the selection itself with `\n` between paragraphs. Only
    /// the selection shows the digits of a page number in a link; elsewhere it is one U+FFFC.
    pub fn selection_text(&self, range: &LocRange, view: EditTextView) -> OpResult<SelectionInfo> {
        let txn = self.yrs_doc().transact();
        let story_id = &range.start.story;
        let story = StoryView::build(self, &txn, story_id, view)
            .ok_or_else(|| OpError::UnknownStory(story_id.clone()))?;
        let locate = |loc: &Loc| -> OpResult<(usize, u32)> {
            let index = story
                .paragraphs
                .iter()
                .position(|paragraph| paragraph.para_id == loc.para)
                .ok_or_else(|| OpError::UnknownPara(loc.para.clone()))?;
            let paragraph = &story.paragraphs[index];
            let len = paragraph.pilcrow - paragraph.start;
            if loc.offset > len {
                return Err(OpError::OutOfBounds {
                    index: loc.offset,
                    len,
                });
            }
            Ok((index, paragraph.offset_of_raw(paragraph.start + loc.offset)))
        };
        let (mut first, mut first_offset) = locate(&range.start)?;
        let (mut last, mut last_offset) = locate(&range.end)?;
        if (last, last_offset) < (first, first_offset) {
            std::mem::swap(&mut first, &mut last);
            std::mem::swap(&mut first_offset, &mut last_offset);
        }
        let start = &story.paragraphs[first];
        let end = &story.paragraphs[last];
        let selected = if first == last {
            start.slice_with_linked_numbers(first_offset, last_offset)
        } else {
            let mut parts = vec![start.slice_with_linked_numbers(first_offset, start.len())];
            parts.extend(
                story.paragraphs[first + 1..last]
                    .iter()
                    .map(|paragraph| paragraph.slice_with_linked_numbers(0, paragraph.len())),
            );
            parts.push(end.slice_with_linked_numbers(0, last_offset));
            parts.join("\n")
        };
        Ok(SelectionInfo {
            para_id: start.para_id.clone(),
            selected_text: selected,
            paragraph_text: start.text.clone(),
            before: start.slice(0, first_offset),
            after: end.slice(last_offset, end.len()),
        })
    }
}

/// Resolves the comment anchors of `story` to story indices, skipping ones that no longer resolve.
pub(crate) fn comment_spans<T: ReadTxn>(txn: &T, story: &str) -> Vec<(u32, u32)> {
    let Some(comments) = txn.get_map(crate::COMMENTS) else {
        return Vec::new();
    };
    let mut spans = Vec::new();
    for (_, value) in comments.iter(txn) {
        let Ok(comment) = value.cast::<MapRef>() else {
            continue;
        };
        let Some(Out::Any(Any::Array(anchors))) = comment.get(txn, "anchors") else {
            continue;
        };
        for anchor in anchors.iter() {
            let Ok(anchor) = crate::decode_anchor(anchor) else {
                continue;
            };
            if anchor.story != story {
                continue;
            }
            if let (Some(start), Some(end)) = (
                sticky_offset(&anchor.start, txn),
                sticky_offset(&anchor.end, txn),
            ) {
                spans.push((start.index, end.index));
            }
        }
    }
    spans
}

/// Paragraph ids a field embed binds as its cached result blocks.
pub(crate) fn field_result_blocks<T: ReadTxn>(story: &StoryView, txn: &T) -> Vec<String> {
    let mut ids = Vec::new();
    for paragraph in &story.paragraphs {
        for (kind, map) in &paragraph.embeds {
            if kind != "field" {
                continue;
            }
            let Some(map) = map else { continue };
            if let Some(Out::Any(Any::Array(blocks))) = map.get(txn, "fieldResultBlocks") {
                ids.extend(blocks.iter().filter_map(|block| match block {
                    Any::String(id) => Some(id.to_string()),
                    _ => None,
                }));
            }
        }
    }
    ids
}

impl From<TextTarget> for EditTarget {
    fn from(target: TextTarget) -> Self {
        match target {
            TextTarget::Paragraph(paragraph) => EditTarget::Paragraph(paragraph),
            TextTarget::Range(range) => EditTarget::Range(range),
            TextTarget::Search { text, within, view } => EditTarget::Search { text, within, view },
        }
    }
}

#[cfg(test)]
mod tests {
    use super::*;
    use crate::{
        EditHistory, EditOperation, EditRequest, EditSource, EditStep, FormatPolicy, Position,
        UndoSession,
    };

    #[test]
    fn read_stories_stop_at_limits_across_stories_and_refund_refused_stories() {
        let doc = EditingDoc::new(100);
        for (story, text) in [
            ("a", "a"),
            ("b", "b"),
            ("c", "c"),
            ("d", "ddddd"),
            ("e", "e"),
        ] {
            doc.create_story(story, text, "Normal", "left").unwrap();
        }
        doc.apply_raw_ops(
            "a",
            vec![RawOp::SetEmbedAttr {
                index: 1,
                key: PPR_INS.to_owned(),
                value: Any::from("rev"),
            }],
            &crate::EditCtx::local("", ""),
        )
        .unwrap();
        let request = ReadStoriesRequest {
            stories: None,
            by_root: false,
            view: EditTextView::Accepted,
            expect_version: None,
        };
        let read = |paragraphs, text_units| {
            let read = doc
                .read_stories_within(&request, ReadBudget::limited(paragraphs, text_units))
                .unwrap();
            let stories: Vec<(String, Option<EditFailureCode>)> = read
                .stories
                .into_iter()
                .map(|story| match story {
                    StoryText::Read { story, .. } => (story, None),
                    StoryText::Refused { story, failure } => (story, Some(failure.code)),
                })
                .collect();
            (stories, read.truncated)
        };
        let all = vec![
            ("a".to_owned(), None),
            ("b".to_owned(), None),
            ("c".to_owned(), None),
            ("d".to_owned(), Some(EditFailureCode::LimitExceeded)),
            ("e".to_owned(), None),
        ];
        assert_eq!(read(10, 4), (all.clone(), false));
        assert_eq!(read(2, 2), (all[..2].to_vec(), true));
        assert_eq!(read(1, 2), (all[..1].to_vec(), true));
        assert_eq!(read(2, 1), (all[..1].to_vec(), true));
    }

    #[test]
    fn read_stories_report_the_full_budget_refusal_and_continue() {
        let doc = EditingDoc::new(100);
        for (story, text) in [("a", "aa"), ("b", "bbxx"), ("c", "c")] {
            doc.create_story(story, text, "Normal", "left").unwrap();
        }
        let ctx = crate::EditCtx::local("", "");
        doc.split_paragraph(
            &ctx,
            Position {
                story: "b".to_owned(),
                index: 2,
            },
            None,
        )
        .unwrap();
        doc.apply_raw_ops(
            "b",
            vec![RawOp::SetEmbedAttr {
                index: 5,
                key: PPR_INS.to_owned(),
                value: Any::from("rev"),
            }],
            &ctx,
        )
        .unwrap();
        let request = ReadStoriesRequest {
            stories: None,
            by_root: false,
            view: EditTextView::Accepted,
            expect_version: None,
        };
        let read = doc
            .read_stories_within(&request, ReadBudget::limited(4, 3))
            .unwrap();
        assert!(!read.truncated);
        assert_eq!(read.stories.len(), 3);
        assert!(matches!(
            &read.stories[0],
            StoryText::Read { story, paragraphs } if story == "a" && paragraphs[0].text == "aa"
        ));
        assert!(matches!(
            &read.stories[1],
            StoryText::Refused { story, failure }
                if story == "b" && failure.code == EditFailureCode::LimitExceeded
        ));
        assert!(matches!(
            &read.stories[2],
            StoryText::Read { story, paragraphs } if story == "c" && paragraphs[0].text == "c"
        ));
    }

    #[test]
    fn read_budgets_count_projected_paragraphs_and_text() {
        let doc = EditingDoc::new(100);
        doc.create_story("body", "abcd", "Normal", "left").unwrap();
        let ctx = EditCtx::local("Author", "2026-01-01T00:00:00Z");
        doc.split_paragraph(&ctx, Position::new("body", 2), None)
            .unwrap();
        doc.delete_range(&ctx.suggesting(), StoryRange::new("body", 2, 3))
            .unwrap();
        let request = ReadStoriesRequest {
            stories: None,
            by_root: false,
            view: EditTextView::Accepted,
            expect_version: None,
        };
        let read = doc
            .read_stories_within(&request, ReadBudget::limited(1, 4))
            .unwrap();
        assert!(!read.truncated);
        assert!(
            matches!(&read.stories[..], [StoryText::Read { paragraphs, .. }]
            if paragraphs.len() == 1 && paragraphs[0].text == "abcd")
        );
        let read = doc
            .read_stories_within(&request, ReadBudget::limited(1, 3))
            .unwrap();
        assert!(!read.truncated);
        assert!(
            matches!(&read.stories[..], [StoryText::Refused { failure, .. }]
            if failure.code == EditFailureCode::LimitExceeded)
        );
    }

    fn texts(story: &StoryView) -> Vec<&str> {
        story.paragraphs.iter().map(|p| p.text.as_str()).collect()
    }

    fn committed_body(doc: &EditingDoc) -> Arc<StoryView> {
        let txn = doc.yrs_doc().transact();
        let story = Views::committed(doc, &txn)
            .story("body", EditTextView::Accepted)
            .unwrap();
        let fresh = StoryView::build(doc, &txn, "body", EditTextView::Accepted).unwrap();
        assert_eq!(texts(&story), texts(&fresh));
        story
    }

    #[test]
    fn committed_story_views_follow_edits_undo_and_remote_updates() {
        fn assert_send_sync<T: Send + Sync>() {}
        assert_send_sync::<ParagraphView>();
        assert_send_sync::<StoryView>();

        let doc = EditingDoc::new(100);
        let para_id = doc.create_story("body", "Alpha", "Normal", "left").unwrap();
        doc.begin_shared_reads();
        let read = || {
            doc.read_scope(|views| Ok(views.story("body", EditTextView::Accepted).unwrap()))
                .unwrap()
                .1
        };
        let initial = read();
        assert!(Arc::ptr_eq(&initial, &read()));
        assert!(Arc::ptr_eq(&initial, &committed_body(&doc)));

        let history = UndoSession::new();
        let request = EditRequest {
            expect_version: doc.version(),
            source: EditSource::Host,
            history: EditHistory::Separate,
            steps: vec![EditStep::new(EditOperation::ReplaceText {
                runs: None,
                target: TextTarget::Paragraph(ParagraphTarget {
                    story: "body".to_owned(),
                    para_id,
                }),
                text: "Beta".to_owned(),
            })],
        };
        assert!(
            doc.apply_edits(&request, &history)
                .unwrap()
                .unwrap()
                .applied
        );
        let edited = committed_body(&doc);
        assert!(!Arc::ptr_eq(&initial, &edited));
        assert_eq!(texts(&edited), ["Beta"]);

        assert!(history.undo());
        let undone = committed_body(&doc);
        assert!(!Arc::ptr_eq(&edited, &undone));
        assert!(!Arc::ptr_eq(&initial, &undone));
        assert_eq!(texts(&undone), ["Alpha"]);

        let peer = EditingDoc::new(200);
        peer.apply_update_v1(&doc.encode_state_as_update_v1())
            .unwrap();
        peer.insert_text(
            &EditCtx::local("", ""),
            Position::new("body", 0),
            "Remote ",
            FormatPolicy::Plain,
        )
        .unwrap();
        doc.apply_update_v1(&peer.encode_state_as_update_v1())
            .unwrap();
        let merged = committed_body(&doc);
        assert!(!Arc::ptr_eq(&undone, &merged));
        assert_eq!(texts(&merged), ["Remote Alpha"]);
        doc.end_shared_reads();
    }

    #[test]
    fn committed_story_views_separate_views_and_reuse_complete_projections() {
        let doc = EditingDoc::new(100);
        doc.create_story("body", "Alpha", "Normal", "left").unwrap();
        doc.begin_shared_reads();
        let accepted = committed_body(&doc);
        let txn = doc.yrs_doc().transact();
        let mut views = Views::committed(&doc, &txn);
        let original = views.story("body", EditTextView::Original).unwrap();
        assert!(!Arc::ptr_eq(&accepted, &original));
        assert!(Arc::ptr_eq(
            &original,
            &Views::committed(&doc, &txn)
                .story("body", EditTextView::Original)
                .unwrap()
        ));
        let (within, complete) = views
            .story_within("body", EditTextView::Accepted, 0)
            .unwrap();
        assert!(complete);
        assert!(Arc::ptr_eq(&accepted, &within));
        assert!(views.story("missing", EditTextView::Accepted).is_none());
        assert_eq!(doc.story_views.lock().unwrap().entries.len(), 2);
        doc.end_shared_reads();
    }

    #[test]
    fn committed_story_views_share_only_inside_nested_scopes() {
        let doc = EditingDoc::new(100);
        doc.create_story("body", "Alpha", "Normal", "left").unwrap();
        doc.end_shared_reads();
        let first = committed_body(&doc);
        let second = committed_body(&doc);
        assert!(!Arc::ptr_eq(&first, &second));
        assert!(doc.story_views.lock().unwrap().entries.is_empty());

        doc.begin_shared_reads();
        let shared = committed_body(&doc);
        assert!(Arc::ptr_eq(&shared, &committed_body(&doc)));
        assert_eq!(doc.story_views.lock().unwrap().entries.len(), 1);
        doc.end_shared_reads();
        assert!(doc.story_views.lock().unwrap().entries.is_empty());
        assert!(!Arc::ptr_eq(&shared, &committed_body(&doc)));
        assert!(doc.story_views.lock().unwrap().entries.is_empty());

        doc.begin_shared_reads();
        doc.begin_shared_reads();
        let nested = committed_body(&doc);
        assert!(!Arc::ptr_eq(&shared, &nested));
        assert!(Arc::ptr_eq(&nested, &committed_body(&doc)));
        doc.end_shared_reads();
        assert_eq!(doc.story_views.lock().unwrap().entries.len(), 1);
        assert!(Arc::ptr_eq(&nested, &committed_body(&doc)));
        doc.end_shared_reads();
        assert!(doc.story_views.lock().unwrap().entries.is_empty());
        assert!(!Arc::ptr_eq(&nested, &committed_body(&doc)));
        assert!(doc.story_views.lock().unwrap().entries.is_empty());
    }

    #[test]
    fn transaction_local_story_views_leave_the_shared_cache_untouched() {
        let doc = EditingDoc::new(100);
        doc.create_story("body", "Alpha", "Normal", "left").unwrap();
        doc.begin_shared_reads();
        let local = {
            let txn = doc.yrs_doc().transact_mut();
            let mut views = Views::new(&doc, &txn);
            let story = views.story("body", EditTextView::Accepted).unwrap();
            assert!(Arc::ptr_eq(
                &story,
                &views.story("body", EditTextView::Accepted).unwrap()
            ));
            assert!(doc.story_views.lock().unwrap().entries.is_empty());
            story
        };
        let shared = committed_body(&doc);
        assert!(!Arc::ptr_eq(&local, &shared));
        let txn = doc.yrs_doc().transact();
        let local = Views::new(&doc, &txn)
            .story("body", EditTextView::Accepted)
            .unwrap();
        assert!(!Arc::ptr_eq(&local, &shared));
        assert!(Arc::ptr_eq(&shared, &committed_body(&doc)));
        assert_eq!(doc.story_views.lock().unwrap().entries.len(), 1);
        doc.end_shared_reads();
    }

    #[test]
    fn installing_source_metadata_retires_committed_story_views() {
        let doc = EditingDoc::new(100);
        crate::seed::seed_from_docx(
            &doc,
            include_bytes!("../tests/fixtures/footnote-anchor.docx"),
        )
        .unwrap();
        doc.begin_shared_reads();
        let before = committed_body(&doc);
        assert!(Arc::ptr_eq(&before, &committed_body(&doc)));
        let metadata = doc.metadata.lock().unwrap().take().unwrap();
        doc.install_source(Arc::into_inner(metadata).unwrap(), 1);
        assert!(!Arc::ptr_eq(&before, &committed_body(&doc)));
        doc.end_shared_reads();
    }
}
