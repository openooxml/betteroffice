#![allow(
    clippy::cloned_ref_to_slice_refs,
    clippy::collapsible_if,
    clippy::collapsible_match,
    clippy::doc_lazy_continuation,
    clippy::excessive_precision,
    clippy::field_reassign_with_default,
    clippy::if_same_then_else,
    clippy::inconsistent_digit_grouping,
    clippy::items_after_test_module,
    clippy::large_enum_variant,
    clippy::manual_contains,
    clippy::manual_is_multiple_of,
    clippy::manual_pattern_char_comparison,
    clippy::manual_repeat_n,
    clippy::manual_unwrap_or,
    clippy::map_clone,
    clippy::int_plus_one,
    clippy::needless_lifetimes,
    clippy::nonminimal_bool,
    clippy::unnecessary_mut_passed,
    clippy::useless_asref,
    clippy::obfuscated_if_else,
    clippy::too_many_arguments,
    clippy::trim_split_whitespace,
    clippy::type_complexity,
    clippy::unnecessary_filter_map,
    clippy::unnecessary_lazy_evaluations,
    clippy::unnecessary_sort_by
)]

//! The collaborative editing schema used by every DOCX editing slice.
//!
//! The load-bearing rule is that a Word story is one continuous [`yrs::TextRef`].
//!
//! OOXML maps to yrs as follows:
//!
//! - a story's ordered `w:p` stream -> one Y.Text stored under its ID in the `stories` Y.Map;
//! - each `w:p` boundary -> one countable Y.Text embed whose nested Y.Map carries `paraId`,
//!   `pStyle`, `alignment`, and paragraph-change values;
//! - adjacent `w:r` properties -> Y.Text formatting attributes (`bold`, `italic`, `fontFamily`,
//!   `fontSize`, `color`, plus opaque attributes);
//! - `w:ins` / `w:del` -> `ins` / `del` Y.Text formatting attributes. A suggested deletion is
//!   retained text with a `del` attribute, never a CRDT deletion;
//! - `w:commentRangeStart` / `w:commentRangeEnd` -> encoded [`StickyIndex`] pairs in the side
//!   `comments` Y.Map. Starts use [`Assoc::After`], ends use [`Assoc::Before`].
//!
//! Internal IDs are `{clientID}:{counter}`. Dense integer `w:id` values are an export concern and
//! must be minted only while serializing OOXML. A paragraph's Word `w14:paraId` is a separate
//! binding on its pilcrow, never derived from its internal ID; see [`ParagraphIdentity`].

#[cfg(test)]
extern crate self as docx_edit;

use std::cell::{Cell, OnceCell, RefCell};
use std::collections::HashSet;
use std::collections::{BTreeMap, BTreeSet, HashMap};
use std::fmt;
use std::rc::{Rc, Weak};
use std::sync::atomic::{AtomicBool, AtomicU32, AtomicU64, Ordering};
use std::sync::{Arc, Mutex};

use yrs::types::text::YChange;
use yrs::types::{Attrs, Delta, Event, PathSegment};
use yrs::updates::decoder::Decode;
use yrs::updates::encoder::Encode;
use yrs::{
    Any, Assoc, ClientID, DeepObservable, Doc, In, Map, MapPrelim, MapRef, OffsetKind, Options,
    Out, ReadTxn, StateVector, StickyIndex, Subscription, Text, TextPrelim, TextRef, Transact,
    TransactionAcqError, Update,
};

use crate::sticky_positions::{sticky_index, sticky_offset};

/// Stands in for the method of [`Doc`] with this name, which only this workspace's version of yrs
/// has: the type's own method is taken where there is one. With the registry's version the
/// formatting behind removed text is cleaned up and written back, as [`ops::remove_units`] does.
#[allow(dead_code)]
trait KeepFormattingBeforeTypes {
    fn keep_formatting_before_types(&self, _keep: bool) {}
}

impl KeepFormattingBeforeTypes for Doc {}

mod batch;
mod checkpoint;
mod comment_references;
pub mod compare;
pub mod content_controls;
mod control_source;
mod control_values;
mod ctx;
mod deterministic;
mod document_properties;
mod empty_cells;
mod fingerprint;
mod fmath;
mod format;
mod geometry;
mod header_footer;
mod heading;
mod identity;
mod inline_content;
mod json_tree;
pub mod layout_request;
mod list_definitions;
mod list_marker;
pub mod media;
mod page_numbers;
mod page_references;
mod paragraph_facts;
mod resident_font;
#[cfg_attr(not(feature = "wasm"), allow(dead_code))]
mod resident_geometry;
mod style_languages;
pub use resident_font::{ResidentFontError, decode_resident_font};
mod op;
mod ops;
pub mod page_read;
mod paragraph_patch_plan;
mod part_metadata;
mod peer_bootstrap;
mod policy;
mod presence;
#[doc(hidden)]
pub mod projection;
mod provenance;
mod queries;
mod raw;
mod read_state;
pub mod read_types;
mod remote_cleanup;
mod repeating_controls;
#[doc(hidden)]
pub mod save;
mod script_fonts;
mod search;
mod section_margins;
mod sections;
mod session_ids;
mod sha256;
mod shape_styles;
pub use sections::SectionInfo;
mod seed;
#[doc(hidden)]
pub use seed::RunInheritance;
mod segment_json;
mod segments;
mod sticky_positions;
mod stories;
pub mod structured;
mod target;
mod unavailable_tables;
mod undo;
mod update_chunks;

pub mod canonical;
pub mod engine;
pub mod frame_delta;
pub mod session;

pub use batch::{
    DocumentVersion, EditApplication, EditFailure, EditFailureCode, EditFailureReason, EditGuard,
    EditHistory, EditOperation, EditPreview, EditReceipt, EditRefusal, EditRequest, EditSource,
    EditStep, EditSuggestion, EditTarget, EditValidation, OnUnsupported, ParagraphInput,
    ResolvedControl, SkippedParagraph, TargetEdge, TextRun,
};
pub use canonical::{CanonicalItem, checksum, project_story, story_checksum, to_canonical_bytes};
pub use ctx::{EditCtx, EditOrigin, SuggestCtx};
pub use engine::{EngineSession, EngineStats, LaidOutPages, LaidOutTable, RegionLayoutProgress};
pub use format::{
    ColorPatch, FontFamilyPatch, FormatPolicy, HYPERLINK, InlineFormatDelta, KeptReason,
    KeptUnchanged, LanguagePatch, Patch, SimpleFormat, StrikePatch, UnderlinePatch,
    highlight_color_name,
};
pub use geometry::{
    GeometryEndpoint, GeometryParagraphOutline, GeometryPositionOutline, GeometryRange,
    GeometryRead, GeometrySentinel, GeometryStoryOutline, OwnedRevisionRange,
};
pub use identity::{
    AnchorResolution, AnchorUnsupported, ParagraphAnchor, ParagraphIdAssignment,
    ParagraphIdDiagnostic, ParagraphIdOrigin, ParagraphIdRefusal, ParagraphIdentities,
    ParagraphIdentity, ParagraphOrigin, ParagraphRef, ParagraphSavePlan, PersistedParagraphIds,
    SourceParagraphRef, SourceStory, SourceStoryKind, SpliceAnchor, SplicedPart,
};
pub use list_definitions::{
    CreatedListDefinition, LIST_DEF, LIST_DEFINITIONS, ListIdentity, ListKind,
    resolve_list_identity,
};
pub use op::{Loc, LocRange, OpError, OpResult, Receipt, SplitReceipt};
pub use ops::paragraph::{
    INDENT_STEP_TWIPS, MergeDirection, ParaAttrDelta, ParaSelector, ResolvedStyleProjection,
    STYLE_CONTROLLED_MARKS, STYLE_CONTROLLED_PARA_ATTRS, TabStop,
};
pub use ops::resolve::ChangeTarget;
pub use ops::table::{
    CellLoc, FragmentCaret, RowFormat, RowHeight, TableFragmentReceipt, TableLocator, TableRange,
    TableReceipt,
};
pub use ops::text::RichRun;
pub use peer_bootstrap::{PeerBootstrap, PeerBootstrapSource, PeerMetadataError};
pub use queries::{
    ChangeInfo, ChangeKind, CommentInfo, FindMatch, FindOptions, LayoutBridge, NavDirection,
    NavUnit, PageContent, PageParagraph, SelectionInfo, TextView,
};
pub use raw::RawOp;
pub use read_state::{RevisionInfo, SelectionContextInfo, TriState};
pub use search::{TextSearchError, TextSearchMatch};
pub use seed::{
    OPAQUE_SEED_BUDGET_BYTES, StyleResolver, field_run_digest, is_opaque_seed_budget_error,
    opaque_seed_budget_exceeded, seed_docx_preview, seed_from_docx, seed_from_docx_with_generation,
};
// Used by betteroffice-docx; not part of the stable API.
#[doc(hidden)]
pub use checkpoint::SessionCheckpoint;
use docx_parse::sort;
#[doc(hidden)]
pub use policy::control_locks_contents;
#[doc(hidden)]
pub use seed::{seed_from_docx_with_generation_and_limits, seed_from_parsed_docx};
use segments::{ParagraphIndex, SegmentIndex, build_indexes};
pub use stories::{
    AllStories, ListStoriesResponse, ListStoryUse, StoryInfo, StoryInfoKind, StorySelection,
};
pub use target::{
    AtomKind, DrawingProperties, EditTextView, FindTextRequest, FindTextResponse, ParagraphList,
    ParagraphTarget, ParagraphText, ReadParagraphsRequest, ReadParagraphsResponse,
    ReadStoriesRequest, ReadStoriesResponse, SearchScope, StoryText, TextAtom, TextMatch,
    TextPosition, TextRange, TextTarget,
};
pub use undo::{DocUndoManager, UNDO_CAPTURE_TIMEOUT_MS, UNDO_DEPTH, UndoCaptureMode, UndoSession};

#[cfg(feature = "wasm")]
pub mod wasm;
#[cfg(feature = "wasm")]
pub mod wasm_memory;

const STORIES: &str = "stories";
const REMOVED_STORIES: &str = "removed_stories";
const COMMENTS: &str = "comments";
/// Kept empty inline elements of the source, each by a sticky anchor into its story.
const RAW_INLINES: &str = "rawInlines";
const PILCROW_KIND: &str = "pilcrow";
const KIND_KEY: &str = "_kind";
const PARA_ID: &str = "paraId";
const INS: &str = "ins";
const DEL: &str = "del";
/// Paragraph-mark insertion revision (suggested split), stored on the pilcrow map.
const PPR_INS: &str = "pPrIns";
/// Paragraph-mark deletion revision (suggested merge/delete), stored on the pilcrow map.
const PPR_DEL: &str = "pPrDel";
/// Paragraph-property revision, stored as OOXML-compatible change records on the pilcrow map.
const PPR_CHANGE: &str = "pPrChange";
/// `_kind` of a hard-break embed.
const BREAK_KIND: &str = "break";
pub const MAX_UPDATE_BYTES: usize = 64 * 1024 * 1024;
const SEED_CLIENT_START: u64 = (1 << 53) - (1 << 49);

pub type EditResult<T> = Result<T, EditError>;
pub type StoryId = String;
pub type ParagraphId = String;
pub type CommentId = String;
pub type RevisionId = String;

/// Cooperative durable authorship metadata for one suggested operation.
///
/// `date` is supplied by the host so native, WASM, and agent peers share one clock policy. yrs
/// transaction origins remain a separate concern used for local-only undo and authority policy.
#[derive(Clone, Debug, Eq, PartialEq)]
pub struct Author {
    pub name: String,
    pub date: String,
}

impl Author {
    pub fn new(name: impl Into<String>, date: impl Into<String>) -> Self {
        Self {
            name: name.into(),
            date: date.into(),
        }
    }
}

#[derive(Clone, Debug, Eq, PartialEq)]
pub struct Position {
    pub story: StoryId,
    /// UTF-16 units, with every embed (including a pilcrow) counting as one unit.
    pub index: u32,
}

impl Position {
    pub fn new(story: impl Into<StoryId>, index: u32) -> Self {
        Self {
            story: story.into(),
            index,
        }
    }
}

#[derive(Clone, Debug, Eq, PartialEq)]
pub struct StoryRange {
    pub story: StoryId,
    pub start: u32,
    pub end: u32,
}

impl StoryRange {
    pub fn new(story: impl Into<StoryId>, start: u32, end: u32) -> Self {
        Self {
            story: story.into(),
            start,
            end,
        }
    }

    pub(crate) fn len(&self) -> EditResult<u32> {
        self.end
            .checked_sub(self.start)
            .ok_or(EditError::InvalidRange {
                start: self.start,
                end: self.end,
            })
    }
}

#[derive(Clone, Debug, PartialEq)]
pub struct ParagraphProperties {
    pub para_id: ParagraphId,
    pub values: BTreeMap<String, Any>,
}

#[derive(Clone, Debug, PartialEq)]
pub enum SegmentContent {
    Text(String),
    Pilcrow(ParagraphProperties),
    /// A non-pilcrow map embed. The public read surface exposes the discriminator
    /// and payload so save can reconstruct structural tables and inline atoms.
    OtherEmbed {
        kind: String,
        payload: BTreeMap<String, Any>,
    },
}

#[derive(Clone, Debug, PartialEq)]
pub struct StorySegment {
    pub content: SegmentContent,
    pub attributes: BTreeMap<String, Any>,
}

/// `segments` split after each pilcrow into units.
fn split_segment_units(segments: Vec<StorySegment>) -> Vec<Vec<StorySegment>> {
    let mut units = Vec::new();
    let mut unit = Vec::new();
    for segment in segments {
        let closes = matches!(segment.content, SegmentContent::Pilcrow(_));
        unit.push(segment);
        if closes {
            units.push(std::mem::take(&mut unit));
        }
    }
    if !unit.is_empty() {
        units.push(unit);
    }
    units
}

/// A 128-bit digest of `segments`' content: equal digests mean equal
/// segments.
pub fn segments_digest(segments: &[StorySegment]) -> u128 {
    use std::hash::{Hash, Hasher};

    /// Two independent word-wise multiply-rotate lanes over the same bytes,
    /// for 128 bits in one walk.
    #[derive(Default)]
    struct Digest {
        low: u64,
        high: u64,
    }
    impl Digest {
        fn add(&mut self, word: u64) {
            self.low = (self.low.rotate_left(5) ^ word).wrapping_mul(0x517c_c1b7_2722_0a95);
            self.high = (self.high ^ word)
                .wrapping_mul(0x9e37_79b9_7f4a_7c15)
                .rotate_left(29);
        }
        fn finish128(&self) -> u128 {
            fn mix(mut value: u64) -> u64 {
                value = (value ^ (value >> 30)).wrapping_mul(0xbf58_476d_1ce4_e5b9);
                value = (value ^ (value >> 27)).wrapping_mul(0x94d0_49bb_1331_11eb);
                value ^ (value >> 31)
            }
            (u128::from(mix(self.high)) << 64) | u128::from(mix(self.low))
        }
    }
    impl Hasher for Digest {
        fn write(&mut self, bytes: &[u8]) {
            let (words, rest) = bytes.as_chunks::<8>();
            for word in words {
                self.add(u64::from_le_bytes(*word));
            }
            let mut tail = [0u8; 8];
            tail[..rest.len()].copy_from_slice(rest);
            self.add(u64::from_le_bytes(tail) ^ ((bytes.len() as u64) << 56));
        }
        fn write_usize(&mut self, i: usize) {
            self.write(&(i as u64).to_le_bytes());
        }
        fn write_isize(&mut self, i: isize) {
            self.write(&(i as i64).to_le_bytes());
        }
        fn finish(&self) -> u64 {
            self.finish128() as u64
        }
    }

    fn any(value: &Any, hasher: &mut Digest) {
        match value {
            Any::Null => 0u8.hash(hasher),
            Any::Undefined => 1u8.hash(hasher),
            Any::Bool(value) => (2u8, value).hash(hasher),
            Any::Number(value) => (3u8, value.to_bits()).hash(hasher),
            Any::BigInt(value) => (4u8, value).hash(hasher),
            Any::String(value) => (5u8, &**value).hash(hasher),
            Any::Buffer(value) => (6u8, &**value).hash(hasher),
            Any::Array(values) => {
                (7u8, values.len()).hash(hasher);
                for value in values.iter() {
                    any(value, hasher);
                }
            }
            Any::Map(entries) => {
                // Map iteration order is arbitrary, so entries combine commutatively.
                let mut combined = 0u128;
                for (key, value) in entries.iter() {
                    let mut entry = Digest::default();
                    key.hash(&mut entry);
                    any(value, &mut entry);
                    combined = combined.wrapping_add(entry.finish128());
                }
                (8u8, entries.len(), combined).hash(hasher);
            }
        }
    }
    fn map(entries: &BTreeMap<String, Any>, hasher: &mut Digest) {
        entries.len().hash(hasher);
        for (key, value) in entries {
            key.hash(hasher);
            any(value, hasher);
        }
    }

    let mut hasher = Digest::default();
    segments.len().hash(&mut hasher);
    for segment in segments {
        match &segment.content {
            SegmentContent::Text(text) => (0u8, text).hash(&mut hasher),
            SegmentContent::Pilcrow(properties) => {
                (1u8, &properties.para_id).hash(&mut hasher);
                map(&properties.values, &mut hasher);
            }
            SegmentContent::OtherEmbed { kind, payload } => {
                (2u8, kind).hash(&mut hasher);
                map(payload, &mut hasher);
            }
        }
        map(&segment.attributes, &mut hasher);
    }
    hasher.finish128()
}

#[derive(Clone, Debug, PartialEq)]
pub struct ParagraphSnapshot {
    pub para_id: ParagraphId,
    pub text: String,
    pub properties: BTreeMap<String, Any>,
    /// The UTF-16 ranges of `text` that are page numbers in links, each one story unit.
    pub(crate) page_numbers: Vec<[u32; 2]>,
}

/// One paragraph of a [`EditingDoc::seed_story`] batch.
#[derive(Clone, Debug, Eq, PartialEq)]
pub struct SeedParagraph {
    pub text: String,
    pub p_style: String,
    pub alignment: String,
}

/// A story's segments still to read.
pub(crate) enum StorySegmentCursor {
    Diffs(std::vec::IntoIter<PendingSegment>),
    Segments(std::vec::IntoIter<StorySegment>),
}

/// One owned diff entry of a [`StorySegmentCursor`].
pub(crate) struct PendingSegment {
    insert: PendingInsert,
    attributes: Option<Box<Attrs>>,
}

enum PendingInsert {
    Value(Any),
    Map(yrs::Hook<MapRef>),
}

impl PendingSegment {
    fn new(diff: yrs::types::text::Diff<YChange>) -> Self {
        let insert = match diff.insert {
            Out::Any(value) => PendingInsert::Value(value),
            Out::YMap(map) => PendingInsert::Map(yrs::SharedRef::hook(&map)),
            _ => PendingInsert::Value(Any::Null),
        };
        Self {
            insert,
            attributes: diff.attributes,
        }
    }

    /// The embedded map this entry holds, if it holds one.
    pub(crate) fn map_hook(&self) -> Option<&yrs::Hook<MapRef>> {
        match &self.insert {
            PendingInsert::Map(hook) => Some(hook),
            PendingInsert::Value(_) => None,
        }
    }
}

impl StorySegmentCursor {
    /// The story's next `limit` segments.
    pub(crate) fn next_chunk<T: ReadTxn>(
        &mut self,
        txn: &T,
        limit: usize,
    ) -> Option<Vec<StorySegment>> {
        match self {
            Self::Diffs(diffs) => diffs
                .by_ref()
                .take(limit)
                .map(|pending| {
                    ooxml_opc::progress::tick();
                    let insert = match pending.insert {
                        PendingInsert::Value(value) => Out::Any(value),
                        PendingInsert::Map(hook) => Out::YMap(hook.get(txn)?),
                    };
                    Some(StorySegment {
                        content: segment_content(insert, txn),
                        attributes: ordered_attrs(pending.attributes.as_deref()),
                    })
                })
                .collect(),
            Self::Segments(segments) => Some(segments.by_ref().take(limit).collect()),
        }
    }

    pub(crate) fn len(&self) -> usize {
        match self {
            Self::Diffs(diffs) => diffs.len(),
            Self::Segments(segments) => segments.len(),
        }
    }

    pub(crate) fn is_empty(&self) -> bool {
        self.len() == 0
    }
}

#[derive(Clone, Debug, Eq, PartialEq)]
pub struct CommentAnchor {
    pub story: StoryId,
    pub start: StickyIndex,
    pub end: StickyIndex,
}

#[derive(Clone, Debug, Eq, PartialEq)]
pub struct ResolvedCommentAnchor {
    pub story: StoryId,
    pub start: u32,
    pub end: u32,
}

/// A kept empty inline element of the source where its anchor now sits: `offset` in story units,
/// `ordinal` its order among the story's kept elements in the source.
#[derive(Clone, Debug, Eq, PartialEq)]
pub struct ResolvedRawMark {
    pub story: StoryId,
    pub offset: u32,
    pub ordinal: u32,
    pub xml: String,
}

#[derive(Debug, Clone, Eq, PartialEq)]
pub enum EditError {
    StoryExists(String),
    StoryNotFound(String),
    /// A table of a live story names this cell while its story is missing or removed. The cell
    /// reads as one empty paragraph and takes no writes.
    CellHasNoStory(String),
    CommentNotFound(String),
    ParagraphNotFound(String),
    InvalidRange {
        start: u32,
        end: u32,
    },
    OutOfBounds {
        index: u32,
        len: u32,
    },
    ExpectedPilcrow {
        story: String,
        index: u32,
    },
    CannotMergeFinalParagraph {
        story: String,
        index: u32,
    },
    InvalidComment(String),
    InvalidStateVector(String),
    InvalidUpdate(String),
    ReservedParagraphKey(String),
    /// A content control around the target locks its contents, as [`OpError::LockedSdt`] says.
    LockedSdt,
}

impl fmt::Display for EditError {
    fn fmt(&self, f: &mut fmt::Formatter<'_>) -> fmt::Result {
        match self {
            Self::StoryExists(id) => write!(f, "story {id:?} already exists"),
            Self::StoryNotFound(id) => write!(f, "story {id:?} was not found"),
            Self::CellHasNoStory(id) => write!(f, "table cell {id:?} has no story"),
            Self::CommentNotFound(id) => write!(f, "comment {id:?} was not found"),
            Self::ParagraphNotFound(id) => write!(f, "paragraph {id:?} was not found"),
            Self::InvalidRange { start, end } => write!(f, "invalid range {start}..{end}"),
            Self::OutOfBounds { index, len } => {
                write!(f, "index {index} is outside the story length {len}")
            }
            Self::ExpectedPilcrow { story, index } => {
                write!(f, "expected a pilcrow embed at {story}:{index}")
            }
            Self::CannotMergeFinalParagraph { story, index } => {
                write!(f, "cannot merge the final paragraph at {story}:{index}")
            }
            Self::InvalidComment(message) => write!(f, "invalid comment: {message}"),
            Self::InvalidStateVector(message) => write!(f, "invalid yrs state vector: {message}"),
            Self::InvalidUpdate(message) => write!(f, "invalid yrs update: {message}"),
            Self::ReservedParagraphKey(key) => {
                write!(f, "paragraph property {key:?} is managed by the schema")
            }
            Self::LockedSdt => f.write_str(op::LOCKED_CONTENT),
        }
    }
}

impl std::error::Error for EditError {}

static DOC_INSTANCES: AtomicU64 = AtomicU64::new(1);

/// Per-story values built at one committed epoch. Older values are never served, so the
/// first value of a newer epoch drops them all at once.
struct EpochCache<T> {
    epoch: u64,
    entries: HashMap<Box<str>, Arc<T>>,
}

impl<T> Default for EpochCache<T> {
    fn default() -> Self {
        Self {
            epoch: 0,
            entries: HashMap::new(),
        }
    }
}

/// The revision each story last changed at. Every committed change to the
/// stories map stamps the stories it touched (content, embedded maps, the
/// story entry itself) with the next revision.
#[derive(Default)]
struct StoryRevisions {
    current: u64,
    structure: u64,
    geometry: u64,
    sections: u64,
    stamped: HashMap<Arc<str>, u64>,
    projection_roots: HashMap<String, u64>,
    live_projection_roots: HashMap<String, HashSet<Arc<str>>>,
    projection_membership: u64,
    /// The revision that last changed each story by more than inserting plain
    /// text: deleting, formatting, embedding, a tracked change or its entry.
    /// Text inserted without revision marks leaves the story's paragraphs,
    /// their properties and its tracked changes as they were.
    marked: HashMap<Arc<str>, u64>,
    /// The story stamped last, and no lower than the newest revision any
    /// other story was stamped at: together they tell whether the commits
    /// since a story last changed touched that story alone.
    newest: Option<Arc<str>>,
    others: u64,
    replacement: Option<(String, StoryTextChange)>,
    /// Changes with every commit that changes `structure`, except a deletion its caller proved
    /// removed only text inside one paragraph ([`EditingDoc::keep_table_structure`]): the
    /// stories' tables, cells and embeds are then as they were. A value is never reused, so two
    /// equal values always mean the same table structure and the same content controls.
    table_structure: u64,
    /// The last value `table_structure` was given.
    tables_minted: u64,
    /// What the latest commit that changed `table_structure` did to the stories.
    table_commit: Option<TableCommit>,
}

/// Classification of the Yrs text event for an indexed replacement.
#[derive(Clone, Copy)]
struct StoryTextChange {
    inserted_or_removed: bool,
    removed_units: u32,
    plain_insertion: bool,
}

/// One commit's changes to the stories, as far as [`StoryRevisions::keep_table_structure`] needs
/// them. Several stamps of one commit (one per observed root) add up here.
struct TableCommit {
    /// The committed epoch the commit started from: commits run their observers before the epoch
    /// moves on.
    epoch: u64,
    /// `table_structure` before the commit.
    before: u64,
    /// The one story whose own text the commit deleted from, and how many units it deleted.
    deleted: Option<(Arc<str>, u32)>,
    /// The commit did more than delete from that story's text: it inserted an embed, changed a
    /// table key or a story entry, or deleted from another story or a nested type.
    structural: bool,
}

/// Inserts plain text into a story's own text and nothing else: no deletion,
/// formatting, embed or revision mark.
fn inserts_plain_text(txn: &yrs::TransactionMut, event: &yrs::types::Event) -> bool {
    let yrs::types::Event::Text(event) = event else {
        return false;
    };
    event.path().len() == 1
        && event.delta(txn).iter().all(|delta| match delta {
            Delta::Retain(_, None) => true,
            Delta::Inserted(Out::Any(Any::String(_)), attrs) => {
                attrs.as_ref().is_none_or(|attrs| {
                    !attrs
                        .keys()
                        .any(|key| matches!(key.as_ref(), INS | DEL | format::RPR_CHANGE))
                })
            }
            _ => false,
        })
}

impl StoryRevisions {
    fn stamp_projection_root(&mut self, story: &Arc<str>) {
        if let Some(root) = projection::projection_root(story) {
            self.projection_roots.insert(root.to_owned(), self.current);
        }
    }

    fn stamp(
        &mut self,
        txn: &yrs::TransactionMut,
        events: &yrs::types::Events,
        stories: bool,
        epoch: u64,
    ) {
        let replacement = if stories {
            self.replacement.take()
        } else {
            None
        };
        let text_change = |event: &yrs::types::Event| {
            let (story, change) = replacement.as_ref()?;
            let path = event.path();
            (matches!(event, Event::Text(_)) && path.len() == 1
                && matches!(path.front(), Some(PathSegment::Key(key)) if key.as_ref() == story.as_str()))
                .then_some(*change)
        };
        self.current += 1;
        if events.iter().any(|event| matches!(event, yrs::types::Event::Map(event)
            if event.keys(txn).keys().any(|key| matches!(key.as_ref(), "sectPr" | "_sectionProperties" | "sectionBreakType")))) {
            self.sections += 1;
        }
        if events.iter().any(|event| {
            if let Some(change) = text_change(event) {
                return change.inserted_or_removed;
            }
            match event {
                Event::Text(event) => event
                    .delta(txn)
                    .iter()
                    .any(|delta| !matches!(delta, Delta::Retain(_, _))),
                Event::Map(event) => {
                    event.path().is_empty()
                        || event.keys(txn).keys().any(|key| {
                            matches!(
                                key.as_ref(),
                                KIND_KEY
                                    | PARA_ID
                                    | "tblPr"
                                    | "grid"
                                    | "rows"
                                    | "cells"
                                    | "story"
                                    | "tcPr"
                                    | "rowspan"
                                    | "colspan"
                                    | "content"
                            )
                        })
                }
                _ => true,
            }
        }) {
            self.geometry += 1;
        }
        // Text deletions are told apart from the rest: a deleted embed (a paragraph mark, a
        // table) arrives as the same `Deleted` as deleted text.
        let mut structural = false;
        let mut deleted: Vec<(Option<Arc<str>>, u32)> = Vec::new();
        for event in events.iter() {
            match event {
                Event::Text(text) => {
                    let units = if let Some(change) = text_change(event) {
                        change.removed_units
                    } else {
                        let mut units = 0u32;
                        for delta in text.delta(txn) {
                            match delta {
                                Delta::Inserted(Out::Any(Any::String(_)), _)
                                | Delta::Retain(_, _) => {}
                                Delta::Deleted(len) => units = units.saturating_add(*len),
                                Delta::Inserted(_, _) => structural = true,
                            }
                        }
                        units
                    };
                    if units > 0 {
                        let path = text.path();
                        let story = match path.front() {
                            Some(PathSegment::Key(story)) if path.len() == 1 => {
                                Some(Arc::clone(story))
                            }
                            _ => None,
                        };
                        deleted.push((story, units));
                    }
                }
                Event::Map(event) => {
                    if event.path().is_empty()
                        || event.keys(txn).keys().any(|key| {
                            matches!(
                                key.as_ref(),
                                KIND_KEY
                                    | "tblPr"
                                    | "grid"
                                    | "rows"
                                    | "cells"
                                    | "story"
                                    | "lock"
                                    | "sdtType"
                                    | "rawPropertiesXml"
                            )
                        })
                    {
                        structural = true;
                    }
                }
                _ => structural = true,
            }
        }
        if structural || !deleted.is_empty() {
            self.structure += 1;
            self.note_table_change(epoch, structural, deleted);
        }
        for event in events.iter() {
            match event.path().front() {
                Some(yrs::types::PathSegment::Key(story)) => {
                    self.touch(story);
                    self.stamp_projection_root(story);
                    if !text_change(event).map_or_else(
                        || inserts_plain_text(txn, event),
                        |change| change.plain_insertion,
                    ) {
                        self.marked.insert(Arc::clone(story), self.current);
                    }
                }
                Some(yrs::types::PathSegment::Index(_)) => {}
                None => {
                    if let yrs::types::Event::Map(entries) = event {
                        for story in entries.keys(txn).keys() {
                            self.touch(story);
                            self.stamp_projection_root(story);
                            if let Some(root) = projection::projection_root(story) {
                                let live = txn.get_map(STORIES).is_some_and(|stories| {
                                    stories.contains_key(txn, story)
                                        && !story_is_removed(txn, story)
                                });
                                if live {
                                    let members = self
                                        .live_projection_roots
                                        .entry(root.to_owned())
                                        .or_default();
                                    if members.is_empty() {
                                        self.projection_membership += 1;
                                    }
                                    members.insert(Arc::clone(story));
                                } else if let Some(members) =
                                    self.live_projection_roots.get_mut(root)
                                {
                                    members.remove(story);
                                    if members.is_empty() {
                                        self.live_projection_roots.remove(root);
                                        self.projection_membership += 1;
                                    }
                                }
                            }
                            self.marked.insert(Arc::clone(story), self.current);
                        }
                    }
                }
            }
        }
    }

    fn touch(&mut self, story: &Arc<str>) {
        if self.newest.as_deref() != Some(&**story)
            && let Some(previous) = self.newest.replace(Arc::clone(story))
        {
            let revision = self.stamped.get(&previous).copied().unwrap_or(0);
            self.others = self.others.max(revision);
        }
        self.stamped.insert(Arc::clone(story), self.current);
    }

    /// Whether no story but `story_id` changed since the commit that last changed `story_id`.
    fn changed_alone(&self, story_id: &str) -> bool {
        self.newest.as_deref() == Some(story_id)
            && self
                .stamped
                .get(story_id)
                .is_some_and(|revision| self.others < *revision)
    }
}

impl StoryRevisions {
    /// Gives `table_structure` a new value for a commit that changed `structure`.
    fn note_table_change(
        &mut self,
        epoch: u64,
        structural: bool,
        deleted: Vec<(Option<Arc<str>>, u32)>,
    ) {
        let before = self.table_structure;
        let commit = match &mut self.table_commit {
            Some(commit) if commit.epoch == epoch => commit,
            slot => slot.insert(TableCommit {
                epoch,
                before,
                deleted: None,
                structural: false,
            }),
        };
        commit.structural |= structural;
        for (story, units) in deleted {
            match (story, &mut commit.deleted) {
                (Some(story), None) => commit.deleted = Some((story, units)),
                (Some(story), Some((seen, total))) if *seen == story => {
                    *total = total.saturating_add(units);
                }
                _ => commit.structural = true,
            }
        }
        self.tables_minted += 1;
        self.table_structure = self.tables_minted;
    }

    /// Takes back the new `table_structure` of the commit from `epoch` when that commit only
    /// deleted `units` units from `story`'s own text, which its caller proved were text inside
    /// one paragraph. Returns whether it did.
    fn keep_table_structure(&mut self, epoch: u64, story: &str, units: u32) -> bool {
        let kept = self.table_commit.as_ref().is_some_and(|commit| {
            commit.epoch == epoch
                && !commit.structural
                && commit
                    .deleted
                    .as_ref()
                    .is_some_and(|(seen, total)| seen.as_ref() == story && *total == units)
        });
        if kept {
            self.table_structure = self.table_commit.take().unwrap().before;
        }
        kept
    }
}

impl<T> EpochCache<T> {
    /// Serves the values of `before` at `after` too, all but `story_id`'s, for a commit between
    /// them that changed no other story.
    fn carry(&mut self, story_id: &str, before: u64, after: u64) {
        if self.epoch != before || after <= before {
            return;
        }
        self.entries.remove(story_id);
        self.epoch = after;
    }

    fn advance(&mut self, before: u64, after: u64) {
        if self.epoch == before {
            self.epoch = after;
        }
    }

    fn get(&self, story_id: &str, epoch: u64) -> Option<Arc<T>> {
        if self.epoch != epoch {
            return None;
        }
        self.entries.get(story_id).cloned()
    }

    fn take(&mut self, story_id: &str, epoch: u64) -> Option<Arc<T>> {
        if self.epoch != epoch {
            return None;
        }
        self.entries.remove(story_id)
    }

    fn insert(&mut self, story_id: &str, epoch: u64, value: Arc<T>) {
        if epoch < self.epoch {
            return;
        }
        if epoch > self.epoch {
            self.entries.clear();
            self.epoch = epoch;
        }
        self.entries.insert(story_id.into(), value);
    }
}

pub(crate) enum UpdateOrigin {
    Remote,
    Local,
    Host,
}

struct SourceNoteSeparators {
    source: Arc<seed::SourceMetadata>,
    state: Result<Option<Arc<[u8]>>, String>,
}

struct TableMembership {
    epoch: u64,
    structure: u64,
    cells: std::collections::HashSet<String>,
}

type CommitHookFn = Box<dyn Fn(&yrs::TransactionMut)>;

#[derive(Default)]
struct CommitHooks {
    next_id: u64,
    hooks: Vec<(u64, CommitHookFn)>,
}

/// Unregisters its commit hook when dropped.
pub(crate) struct CommitHook {
    hooks: Weak<RefCell<CommitHooks>>,
    id: u64,
}

impl Drop for CommitHook {
    fn drop(&mut self) {
        if let Some(hooks) = self.hooks.upgrade() {
            hooks.borrow_mut().hooks.retain(|(id, _)| *id != self.id);
        }
    }
}

#[derive(Default)]
struct WorkCounts {
    whole_story_reads: AtomicU64,
    paragraph_reads: AtomicU64,
    story_index_builds: AtomicU64,
    provenance_captures: AtomicU64,
    provenance_story_scans: AtomicU64,
}

#[derive(Clone, Default)]
struct SavedRevisionIds {
    ledger: BTreeMap<u32, Option<String>>,
    held_version: Option<DocumentVersion>,
}

/// A single yrs replica of the DOCX editing model.
pub struct EditingDoc {
    doc: Doc,
    page_numbers: Arc<page_numbers::Fields>,
    pub(crate) package_depth: Cell<usize>,
    client_id: u64,
    joined_seed_clients: OnceCell<BTreeMap<u64, u32>>,
    ids: session_ids::SessionIds,
    checkpoint_ids: Mutex<std::collections::BTreeMap<u64, Arc<session_ids::SessionIds>>>,
    saved_revision_ids: Mutex<SavedRevisionIds>,
    direct_batches: AtomicBool,
    direct_batches_applied: AtomicU64,
    host_edit_depth: Arc<AtomicU32>,
    /// Bumped once per committed update (local ops, remote merges, undo/redo); segment
    /// indexes and chunk snapshots older than the current value are rebuilt on next lookup.
    epoch: Arc<AtomicU64>,
    /// Process-unique identity of this replica object.
    instance: u64,
    /// Rotated whenever the replica's content or retained source is replaced.
    version_nonce: AtomicU64,
    /// The epoch at which the stories held exactly what seeding the retained source writes, or
    /// `u64::MAX` when they never did since that source was retained.
    seeded_epoch: AtomicU64,
    shape_styles: Mutex<shape_styles::ResolverCache>,
    metadata: Mutex<Option<Arc<seed::SourceMetadata>>>,
    /// The retained source while what it noted at opening holds here: one person has the document
    /// open, and nothing was merged into it since.
    own_layout: RefCell<Option<Arc<seed::SourceMetadata>>>,
    segment_indexes: Mutex<EpochCache<SegmentIndex>>,
    paragraph_indexes: Mutex<EpochCache<ParagraphIndex>>,
    work_counts: WorkCounts,
    save_story_states: Arc<Mutex<identity::StoryStateCache>>,
    /// The `hf:` stories the document held when a peer filled it; unset for its opener.
    headers_when_filled: Mutex<Option<BTreeSet<String>>>,
    provenance: Arc<Mutex<provenance::Provenance>>,
    /// A save seed state prime in progress; see [`EditingDoc::prime_save_seed_states_slice`].
    prime_progress: Mutex<Option<identity::PrimeProgress>>,
    prime_last_slice_cost: AtomicU64,
    /// The `max_bytes` the last prime slice left unspent.
    #[cfg(test)]
    prime_last_slice_left: AtomicU64,
    #[cfg(test)]
    save_story_cache_disabled: AtomicBool,
    sticky_positions: Mutex<sticky_positions::StickyPositions>,
    chunk_snapshots: Mutex<EpochCache<Vec<ops::Chunk>>>,
    revision_lists: Mutex<read_state::RevisionLists>,
    table_membership: Mutex<Option<TableMembership>>,
    content_locks: Mutex<policy::ContentLocks>,
    resident_geometry: Mutex<HashMap<String, resident_geometry::ResidentGeometryIndex>>,
    shared_read_depth: AtomicU32,
    /// Story projections held only inside a shared-read scope.
    story_views: Mutex<EpochCache<target::StoryView>>,
    paragraph_facts: Mutex<paragraph_facts::FactsCache>,
    source: Arc<Mutex<Option<identity::SourcePackage>>>,
    projection: Mutex<Box<projection::ProjectionCache>>,
    projection_markers: Arc<Mutex<projection::MarkerIndex>>,
    media: Mutex<Option<Arc<docx_parse::media::MediaTable>>>,
    media_sources: Mutex<media::MediaSources>,
    source_note_separators: Mutex<Option<SourceNoteSeparators>>,
    loaded_note_separator_state: Mutex<Option<Arc<[u8]>>>,
    seen: identity::SeenCell,
    scan_cache: identity::ScanCache,
    story_revisions: Arc<Mutex<StoryRevisions>>,
    remote_deletions: remote_cleanup::RemoteDeletions,
    keeps_deleted: Arc<AtomicBool>,
    commit_hooks: Rc<RefCell<CommitHooks>>,
    _update_sub: Subscription,
    _story_revision_subs: [Subscription; 2],
    _projection_marker_subs: [Subscription; 2],
    _seen_subs: Vec<Subscription>,
}

impl EditingDoc {
    /// Creates a browser-compatible replica. All public positions use UTF-16 offsets.
    pub fn new(client_id: u64) -> Self {
        Self::build(client_id, false)
    }

    fn build(client_id: u64, keeps_deleted: bool) -> Self {
        let mut options = Options::with_client_id(ClientID::new(client_id));
        options.offset_kind = OffsetKind::Utf16;
        // yrs fixes GC at construction; the observer below collects until `keep_deleted`.
        options.skip_gc = true;
        let doc = Doc::with_options(options);
        // Root shared types are schema declarations; their contents are still changed only in the
        // explicit transactions below.
        doc.get_or_insert_map(STORIES);
        doc.get_or_insert_map(REMOVED_STORIES);
        doc.get_or_insert_map(COMMENTS);
        doc.get_or_insert_map(RAW_INLINES);
        doc.get_or_insert_map(part_metadata::PART_METADATA);
        doc.get_or_insert_map(shape_styles::SHAPE_STYLES);
        doc.get_or_insert_map(document_properties::DOCUMENT_PROPERTIES);
        doc.get_or_insert_map(style_languages::STYLE_LANGUAGES);
        doc.get_or_insert_map(list_definitions::LIST_DEFINITIONS);
        doc.get_or_insert_map(section_margins::SECTION_MARGINS);
        doc.get_or_insert_map(identity::PARAGRAPH_IDS);
        doc.get_or_insert_map(identity::SOURCE_PARAGRAPH_IDS);
        doc.get_or_insert_map(identity::SESSION);
        let epoch = Arc::new(AtomicU64::new(0));
        let observed = Arc::clone(&epoch);
        let story_revisions = Arc::new(Mutex::new(StoryRevisions::default()));
        let revisions = Arc::clone(&story_revisions);
        let keeps_deleted = Arc::new(AtomicBool::new(keeps_deleted));
        let keeping = Arc::clone(&keeps_deleted);
        let commit_hooks = Rc::new(RefCell::new(CommitHooks::default()));
        let hooks = Rc::clone(&commit_hooks);
        // The doc's only after_transaction observer, since yrs runs those in no fixed order: bumps
        // on any store-changing commit without encoding an update, runs the commit hooks in
        // registration order, then collects last, where yrs would.
        let update_sub = doc
            .observe_after_transaction(move |txn| {
                revisions.lock().unwrap().replacement = None;
                if !txn.delete_set().is_empty() || txn.after_state() != txn.before_state() {
                    observed.fetch_add(1, Ordering::Relaxed);
                }
                for (_, hook) in &hooks.borrow().hooks {
                    hook(txn);
                }
                if !keeping.load(Ordering::Relaxed) && !txn.delete_set().is_empty() {
                    let deleted = txn.delete_set().clone();
                    txn.gc(Some(&deleted));
                }
            })
            .expect("a fresh doc accepts an update observer");
        let save_story_states = Arc::new(Mutex::new(identity::StoryStateCache::default()));
        let stamped = Arc::clone(&story_revisions);
        let cached = Arc::clone(&save_story_states);
        // yrs runs deep observers before the after_transaction observer above, so they read the
        // epoch the commit started from.
        let committed = Arc::clone(&epoch);
        let story_revision_sub = doc
            .get_or_insert_map(STORIES)
            .observe_deep(move |txn, events| {
                stamped
                    .lock()
                    .unwrap()
                    .stamp(txn, events, true, committed.load(Ordering::Relaxed));
                identity::StoryStateCache::evict_root_changes(&cached, txn, events);
            });
        let stamped = Arc::clone(&story_revisions);
        let cached = Arc::clone(&save_story_states);
        let committed = Arc::clone(&epoch);
        let removed_story_sub =
            doc.get_or_insert_map(REMOVED_STORIES)
                .observe_deep(move |txn, events| {
                    stamped.lock().unwrap().stamp(
                        txn,
                        events,
                        false,
                        committed.load(Ordering::Relaxed),
                    );
                    identity::StoryStateCache::evict_root_changes(&cached, txn, events);
                });
        let (projection_markers, projection_marker_subs) = projection::MarkerIndex::watch(&doc);
        let seen = identity::SeenCell::default();
        let seen_subs = identity::observe_seen(&doc, &seen);
        Self {
            doc,
            page_numbers: Arc::default(),
            package_depth: Cell::new(0),
            client_id,
            joined_seed_clients: OnceCell::new(),
            ids: session_ids::SessionIds::new(client_id),
            checkpoint_ids: Mutex::default(),
            saved_revision_ids: Mutex::default(),
            direct_batches: AtomicBool::new(false),
            direct_batches_applied: AtomicU64::new(0),
            host_edit_depth: Arc::new(AtomicU32::new(0)),
            epoch,
            instance: DOC_INSTANCES.fetch_add(1, Ordering::Relaxed),
            version_nonce: AtomicU64::new(batch::mint_nonce(client_id, 0)),
            seeded_epoch: AtomicU64::new(u64::MAX),
            metadata: Mutex::new(None),
            own_layout: RefCell::default(),
            shape_styles: Mutex::default(),
            segment_indexes: Mutex::default(),
            paragraph_indexes: Mutex::default(),
            work_counts: WorkCounts::default(),
            save_story_states,
            headers_when_filled: Mutex::new(None),
            provenance: Arc::default(),
            prime_progress: Mutex::new(None),
            prime_last_slice_cost: AtomicU64::new(0),
            #[cfg(test)]
            prime_last_slice_left: AtomicU64::new(0),
            #[cfg(test)]
            save_story_cache_disabled: AtomicBool::new(false),
            sticky_positions: Mutex::default(),
            chunk_snapshots: Mutex::default(),
            revision_lists: Mutex::default(),
            table_membership: Mutex::default(),
            content_locks: Mutex::default(),
            resident_geometry: Mutex::default(),
            shared_read_depth: AtomicU32::new(0),
            story_views: Mutex::default(),
            paragraph_facts: Mutex::default(),
            source: Arc::new(Mutex::new(None)),
            projection: Mutex::default(),
            projection_markers,
            media: Mutex::new(None),
            media_sources: Mutex::default(),
            source_note_separators: Mutex::default(),
            loaded_note_separator_state: Mutex::default(),
            seen,
            scan_cache: identity::ScanCache::default(),
            story_revisions,
            remote_deletions: remote_cleanup::RemoteDeletions::default(),
            keeps_deleted,
            commit_hooks,
            _update_sub: update_sub,
            _story_revision_subs: [story_revision_sub, removed_story_sub],
            _projection_marker_subs: projection_marker_subs,
            _seen_subs: seen_subs,
        }
    }

    /// Runs `hook` after every commit, in registration order and before the commit's deleted
    /// content is collected, until the returned handle drops.
    pub(crate) fn observe_commit(
        &self,
        hook: impl Fn(&yrs::TransactionMut) + 'static,
    ) -> CommitHook {
        let mut hooks = self.commit_hooks.borrow_mut();
        let id = hooks.next_id;
        hooks.next_id += 1;
        hooks.hooks.push((id, Box::new(hook)));
        CommitHook {
            hooks: Rc::downgrade(&self.commit_hooks),
            id,
        }
    }

    /// Whether this replica keeps deleted content instead of collecting it.
    pub(crate) fn keeps_deleted(&self) -> bool {
        self.keeps_deleted.load(Ordering::Relaxed)
    }

    /// Stops collecting deleted content for the rest of this replica's life. Clearing an undo
    /// manager's redo stack unkeeps the parents of deleted items its undo stack still keeps, so
    /// collecting such a parent would free what those items point to. Collection runs in an
    /// `after_transaction` callback that yrs orders arbitrarily against callbacks added through
    /// [`Self::yrs_doc`], so a raw yrs `UndoManager` or `after_transaction` observer may see a
    /// transaction's deletions already collected unless this is called before it attaches.
    pub fn keep_deleted(&self) {
        self.keeps_deleted.store(true, Ordering::Relaxed);
    }

    fn with_retained_deleted<T>(&self, load: impl FnOnce() -> T) -> T {
        struct ResumeCollection<'a>(&'a AtomicBool);

        impl Drop for ResumeCollection<'_> {
            fn drop(&mut self) {
                self.0.store(false, Ordering::Relaxed);
            }
        }

        let _resume = (!self.keeps_deleted.swap(true, Ordering::Relaxed))
            .then(|| ResumeCollection(&self.keeps_deleted));
        load()
    }

    #[doc(hidden)]
    pub fn set_direct_batches(&self, on: bool) {
        self.direct_batches.store(on, Ordering::Relaxed);
    }

    #[doc(hidden)]
    pub fn direct_batches_applied(&self) -> u64 {
        self.direct_batches_applied.load(Ordering::Relaxed)
    }

    /// The optimistic-concurrency token of this replica's committed state.
    ///
    /// It changes with every committed change (local, remote, undo and redo) and whenever the
    /// document or its retained source is replaced. It is scoped to this replica: equal tokens
    /// from different replicas mean nothing.
    pub fn version(&self) -> DocumentVersion {
        batch::version_token(
            self.version_nonce.load(Ordering::Relaxed),
            self.epoch.load(Ordering::Relaxed),
        )
    }

    /// Invalidates every version handed out so far. `entropy` is mixed into the new nonce.
    pub(crate) fn rotate_version(&self, entropy: u64) {
        #[cfg(all(
            target_family = "wasm",
            target_os = "unknown",
            not(all(feature = "wasm", target_arch = "wasm32"))
        ))]
        let entropy = self.bare_wasm_version_entropy(entropy);
        self.save_story_states.lock().unwrap().clear();
        self.version_nonce.store(
            batch::mint_nonce(self.client_id, entropy),
            Ordering::Relaxed,
        );
    }

    #[cfg(any(
        test,
        all(
            target_family = "wasm",
            target_os = "unknown",
            not(all(feature = "wasm", target_arch = "wasm32"))
        )
    ))]
    fn bare_wasm_version_entropy(&self, entropy: u64) -> u64 {
        batch::splitmix64(entropy ^ batch::splitmix64(self.opening_package_hash()))
    }

    /// Retains the opened package's style and structure context and rotates the version.
    pub(crate) fn install_source(&self, source: seed::SourceMetadata, entropy: u64) {
        let mut projection = self.projection.lock().unwrap();
        let source = Arc::new(source);
        let read = source.read();
        let own = read.pinned && read.provenance.breaks_follow_changes;
        self.set_own_layout(own.then(|| Arc::clone(&source)));
        *self.metadata.lock().unwrap() = Some(source);
        projection.invalidate_stories();
        // Story projections read the source, so none built before it is served again.
        self.epoch.fetch_add(1, Ordering::Relaxed);
        self.rotate_version(entropy);
    }

    pub(crate) fn own_layout(&self) -> Option<Arc<seed::SourceMetadata>> {
        self.own_layout.borrow().clone()
    }

    fn set_own_layout(&self, source: Option<Arc<seed::SourceMetadata>>) {
        // Removed text then leaves the formatting of the embeds behind it alone, which
        // `remove_units` would otherwise write anew each time, and a source break goes only with
        // its own change.
        self.doc.keep_formatting_before_types(source.is_some());
        *self.own_layout.borrow_mut() = source;
    }

    /// Hands the retained source over to another replica.
    pub(crate) fn take_source_metadata(&self) -> Option<Arc<seed::SourceMetadata>> {
        self.set_own_layout(None);
        self.metadata.lock().unwrap().take()
    }

    pub(crate) fn source_metadata(&self) -> Option<Arc<seed::SourceMetadata>> {
        self.metadata.lock().unwrap().clone()
    }

    /// The styles of `source` in `story`, with what the style of the table gives where it is a cell:
    /// also in a session that joined another.
    pub(crate) fn styles_in<'a>(
        &self,
        source: &'a seed::SourceMetadata,
        story: &str,
    ) -> std::borrow::Cow<'a, seed::StyleResolver> {
        if source.lacks_table_styles(story)
            && let Some(index) = self.source_index()
        {
            source.prepare_patch_table_styles(story, &index);
        }
        source.story_styles(story)
    }

    /// [`Self::rebase_comment_writes`] after loading the state of another session.
    pub(crate) fn rebase_loaded_comment_writes(&self, written: HashSet<(String, Option<String>)>) {
        self.rebase_comment_writes(written);
        if let Some(source) = self.source_metadata() {
            source.read().comment_writes.mark_loaded();
        }
    }

    pub(crate) fn rebase_comment_writes(&self, mut written: HashSet<(String, Option<String>)>) {
        let Some(source) = self.source_metadata() else {
            return;
        };
        let read = source.read();
        let txn = self.doc.transact();
        if let Some(comments) = txn.get_map(COMMENTS) {
            for source_comment in &read.comments {
                let Some(comment) = comments
                    .get(&txn, &source_comment.id)
                    .and_then(|value| value.cast::<MapRef>().ok())
                else {
                    continue;
                };
                for (key, placeholder) in [
                    ("author", Any::String("".into())),
                    ("date", Any::String("".into())),
                    ("parentId", Any::Null),
                    ("body", Any::Null),
                    ("done", Any::Bool(false)),
                ] {
                    let authored = match comment.get(&txn, key) {
                        Some(Out::Any(value)) => value != placeholder,
                        _ => true,
                    };
                    if authored {
                        written.insert((source_comment.id.clone(), Some(key.to_owned())));
                    }
                }
            }
        }
        read.comment_writes.replace(written);
    }

    #[doc(hidden)]
    pub fn committed_epoch(&self) -> u64 {
        self.epoch.load(Ordering::Relaxed)
    }

    #[allow(dead_code)]
    pub(crate) fn invalidate_projections(&self) {
        self.save_story_states.lock().unwrap().clear();
        self.projection.lock().unwrap().invalidate_stories();
        self.epoch.fetch_add(1, Ordering::Relaxed);
    }

    /// Cached segment geometry for `story_id`, rebuilt when the doc changes.
    #[cfg_attr(not(feature = "wasm"), allow(dead_code))]
    pub(crate) fn segment_index(&self, story_id: &str) -> EditResult<Arc<SegmentIndex>> {
        let epoch = self.committed_epoch();
        if let Some(index) = self.segment_indexes.lock().unwrap().get(story_id, epoch)
            && !index.geometry_stale
        {
            return Ok(index);
        }
        self.build_story_indexes(story_id)
            .map(|(segments, _)| segments)
    }

    pub(crate) fn paragraph_index(&self, story_id: &str) -> EditResult<Arc<ParagraphIndex>> {
        let epoch = self.committed_epoch();
        if let Some(index) = self.paragraph_indexes.lock().unwrap().get(story_id, epoch) {
            return Ok(index);
        }
        match self.build_story_indexes(story_id) {
            Ok((_, paragraphs)) => Ok(paragraphs),
            Err(EditError::CellHasNoStory(_)) => empty_cells::EmptyCell::new(story_id)
                .doc()
                .paragraph_index(story_id),
            Err(error) => Err(error),
        }
    }

    fn build_story_indexes(
        &self,
        story_id: &str,
    ) -> EditResult<(Arc<SegmentIndex>, Arc<ParagraphIndex>)> {
        let txn = self.doc.transact();
        self.build_story_indexes_in(story_id, &txn)
    }

    fn build_story_indexes_in(
        &self,
        story_id: &str,
        txn: &impl ReadTxn,
    ) -> EditResult<(Arc<SegmentIndex>, Arc<ParagraphIndex>)> {
        // Commits bump the epoch while they hold the store's write lock, so this read txn pins it
        // to the snapshot being indexed.
        let epoch = self.committed_epoch();
        let story = story_ref(txn, story_id)?;
        self.work_counts
            .story_index_builds
            .fetch_add(1, Ordering::Relaxed);
        let (segments, paragraphs) = build_indexes(&story, txn);
        let segments = Arc::new(segments);
        let paragraphs = Arc::new(paragraphs);
        self.segment_indexes
            .lock()
            .unwrap()
            .insert(story_id, epoch, Arc::clone(&segments));
        self.paragraph_indexes
            .lock()
            .unwrap()
            .insert(story_id, epoch, Arc::clone(&paragraphs));
        Ok((segments, paragraphs))
    }

    fn formatted_story_indexes_in(
        &self,
        story_id: &str,
        txn: &impl ReadTxn,
    ) -> EditResult<(Arc<SegmentIndex>, Arc<ParagraphIndex>)> {
        let epoch = self.committed_epoch();
        let segments = self.segment_indexes.lock().unwrap().get(story_id, epoch);
        let paragraphs = self.paragraph_indexes.lock().unwrap().get(story_id, epoch);
        match (segments, paragraphs) {
            (Some(segments), Some(paragraphs)) if segments.formatted_segment_units().is_some() => {
                Ok((segments, paragraphs))
            }
            _ => self.build_story_indexes_in(story_id, txn),
        }
    }

    pub(crate) fn advance_indexes_after_text_insert(
        &self,
        story_id: &str,
        before: u64,
        after: u64,
        index: u32,
        text: &str,
    ) {
        self.advance_indexes_after_formatted_text_insert(
            story_id, before, after, index, text, None,
        );
    }

    pub(crate) fn advance_indexes_after_formatted_text_insert(
        &self,
        story_id: &str,
        before: u64,
        after: u64,
        index: u32,
        text: &str,
        attrs: Option<&Attrs>,
    ) {
        if before.checked_add(1) != Some(after) {
            return;
        }
        let index = self.text_insert_index(story_id, before, index);
        let at = self
            .paragraph_indexes
            .lock()
            .unwrap()
            .get(story_id, before)
            .and_then(|paragraphs| {
                paragraphs
                    .para_at(index)
                    .filter(|para| index >= para.node_start)
                    .map(|para| (para.para_id.to_string(), index - para.node_start))
            });
        self.advance_resident_geometry(
            story_id,
            before,
            after,
            at.as_ref()
                .map(|(id, offset)| {
                    [(
                        id.as_str(),
                        *offset,
                        text.encode_utf16().count() as i64,
                        true,
                    )]
                })
                .as_ref()
                .map(|moves| moves.as_slice()),
        );
        let alone = self.changed_alone(story_id);
        {
            let mut indexes = self.paragraph_indexes.lock().unwrap();
            let taken = indexes.take(story_id, before);
            if alone {
                indexes.carry(story_id, before, after);
            }
            if let Some(mut paragraphs) = taken {
                if Arc::make_mut(&mut paragraphs)
                    .shift_for_text_insert(index, text.encode_utf16().count() as u32)
                {
                    indexes.insert(story_id, after, paragraphs);
                }
            }
        }
        let mut indexes = self.segment_indexes.lock().unwrap();
        let taken = indexes.take(story_id, before);
        if alone {
            indexes.carry(story_id, before, after);
        }
        if let Some(mut segments) = taken
            && !segments.geometry_stale
        {
            let segments_mut = Arc::make_mut(&mut segments);
            let shifted = match attrs {
                Some(attrs) => {
                    segments_mut.shift_for_text_insert_formatted(index, text, Some(attrs))
                }
                None => segments_mut.shift_for_text_insert(index, text),
            };
            if shifted {
                indexes.insert(story_id, after, segments);
            }
        }
        self.advance_table_membership(before, after);
    }

    /// Where inline text inserted at `index` lands: past the block embeds leading its paragraph.
    pub(crate) fn text_insert_index(&self, story_id: &str, epoch: u64, index: u32) -> u32 {
        let cached = self.paragraph_indexes.lock().unwrap().get(story_id, epoch);
        if let Some(paragraphs) = cached {
            return paragraphs
                .para_at(index)
                .filter(|para| index < para.node_start)
                .map_or(index, |para| para.node_start);
        }
        let txn = self.yrs_doc().transact();
        let Some(story) = story_text(&txn, story_id) else {
            return index;
        };
        crate::ops::past_leading_blocks(&story, &txn, index)
    }

    /// Advances cached story indexes after a single plain text deletion.
    pub(crate) fn advance_indexes_after_text_delete(
        &self,
        story_id: &str,
        before: u64,
        after: u64,
        start: u32,
        end: u32,
    ) {
        if before.checked_add(1) != Some(after) {
            return;
        }
        let at = self
            .paragraph_indexes
            .lock()
            .unwrap()
            .get(story_id, before)
            .and_then(|paragraphs| {
                paragraphs
                    .para_at(start)
                    .filter(|para| start <= end && start >= para.node_start && end <= para.pilcrow)
                    .map(|para| (para.para_id.to_string(), end - para.node_start))
            });
        self.advance_resident_geometry(
            story_id,
            before,
            after,
            at.as_ref()
                .map(|(id, offset)| {
                    [(
                        id.as_str(),
                        *offset,
                        -i64::from(end.saturating_sub(start)),
                        false,
                    )]
                })
                .as_ref()
                .map(|moves| moves.as_slice()),
        );
        let alone = self.changed_alone(story_id);
        {
            let mut indexes = self.paragraph_indexes.lock().unwrap();
            let taken = indexes.take(story_id, before);
            if alone {
                indexes.carry(story_id, before, after);
            }
            if let Some(mut paragraphs) = taken {
                if Arc::make_mut(&mut paragraphs).shift_for_text_delete(start, end) {
                    indexes.insert(story_id, after, paragraphs);
                }
            }
        }
        let mut indexes = self.segment_indexes.lock().unwrap();
        let taken = indexes.take(story_id, before);
        if alone {
            indexes.carry(story_id, before, after);
        }
        if let Some(mut segments) = taken {
            if !segments.geometry_stale
                && Arc::make_mut(&mut segments).shift_for_text_delete(start, end)
            {
                indexes.insert(story_id, after, segments);
            }
        }
        drop(indexes);
        self.keep_table_structure(story_id, before, after, end.saturating_sub(start));
        self.advance_table_membership(before, after);
    }

    /// Whether no story but `story_id` changed since the commit that last changed `story_id`.
    fn changed_alone(&self, story_id: &str) -> bool {
        self.story_revisions.lock().unwrap().changed_alone(story_id)
    }

    /// Keeps the table structure revision through the one commit from `before` to `after`, when
    /// the caller proved it deleted `units` units of text inside one paragraph of `story_id` (a
    /// plain deletion, or the deletion half of a plain replacement) and the commit did nothing
    /// else to the stories' structure.
    pub(crate) fn keep_table_structure(&self, story_id: &str, before: u64, after: u64, units: u32) {
        if before.checked_add(1) != Some(after) || units == 0 {
            return;
        }
        self.story_revisions
            .lock()
            .unwrap()
            .keep_table_structure(before, story_id, units);
    }

    /// Whether `[start, end)` of `story_id` holds only text: no paragraph mark, embed or table.
    pub(crate) fn holds_only_text(&self, story_id: &str, start: u32, end: u32) -> bool {
        let txn = self.doc.transact();
        let Some(story) = story_text(&txn, story_id) else {
            return false;
        };
        if start >= end || end > story.len(&txn) {
            return false;
        }
        self.formatted_story_indexes_in(story_id, &txn)
            .ok()
            .and_then(|(segments, paragraphs)| {
                ops::IndexedStory::new(segments, paragraphs)
                    .snapshot_window(&txn, start, end, false)
            })
            .unwrap_or_else(|| ops::snapshot_range(&story, &txn, start, end))
            .iter()
            .all(|chunk| matches!(chunk.kind, ops::ChunkKind::Text(_)))
    }

    fn advance_indexes_after_replacement(
        &self,
        story_id: &str,
        before: u64,
        after: u64,
        replacement: ops::text::IndexedReplacement,
        resident: bool,
    ) {
        if before.checked_add(1) != Some(after) {
            return;
        }
        if resident {
            let start = replacement.start;
            let end = start + replacement.removed;
            let paragraph = self
                .paragraph_indexes
                .lock()
                .unwrap()
                .get(story_id, before)
                .and_then(|index| index.para_at(start))
                .filter(|para| start >= para.node_start && end <= para.pilcrow);
            let moves = paragraph.as_ref().map(|para| {
                [
                    (
                        para.para_id.as_ref(),
                        end - para.node_start,
                        -i64::from(replacement.removed),
                        false,
                    ),
                    (
                        para.para_id.as_ref(),
                        start - para.node_start,
                        i64::from(replacement.inserted),
                        true,
                    ),
                ]
            });
            self.advance_resident_geometry(
                story_id,
                before,
                after,
                moves.as_ref().map(|moves| moves.as_slice()),
            );
            self.advance_table_membership(before, after);
        }
        let mut paragraph_cache = self.paragraph_indexes.lock().unwrap();
        let mut segment_cache = self.segment_indexes.lock().unwrap();
        let (Some(mut paragraphs), Some(mut segments)) = (
            paragraph_cache.take(story_id, before),
            segment_cache.take(story_id, before),
        ) else {
            return;
        };
        if replacement.advance(
            Arc::make_mut(&mut paragraphs),
            Arc::make_mut(&mut segments),
            resident,
        ) {
            paragraph_cache.advance(before, after);
            segment_cache.advance(before, after);
            paragraph_cache.insert(story_id, after, paragraphs);
            segment_cache.insert(story_id, after, segments);
        }
    }

    fn advance_table_membership(&self, before: u64, after: u64) {
        let structure = self.story_revisions.lock().unwrap().structure;
        let mut membership = self.table_membership.lock().unwrap();
        if let Some(membership) = membership.as_mut()
            && membership.epoch == before
        {
            membership.epoch = after;
            membership.structure = structure;
        }
    }

    /// Shared `ops::snapshot` for `story_id`, rebuilt per committed epoch.
    pub(crate) fn chunk_snapshot<T: ReadTxn>(
        &self,
        story_id: &str,
        story: &TextRef,
        txn: &T,
    ) -> Arc<Vec<ops::Chunk>> {
        let epoch = self.epoch.load(Ordering::Relaxed);
        if let Some(chunks) = self.chunk_snapshots.lock().unwrap().get(story_id, epoch) {
            return chunks;
        }
        let chunks = Arc::new(ops::snapshot(story, txn));
        self.chunk_snapshots
            .lock()
            .unwrap()
            .insert(story_id, epoch, Arc::clone(&chunks));
        chunks
    }

    pub fn client_id(&self) -> u64 {
        self.client_id
    }

    /// Until the matching `end_shared_reads`, committed reads share story projections of each document state.
    pub fn begin_shared_reads(&self) {
        self.shared_read_depth.fetch_add(1, Ordering::Relaxed);
    }

    /// Ends a shared-read scope, dropping shared story projections when the last scope ends.
    pub fn end_shared_reads(&self) {
        let mut views = self.story_views.lock().unwrap();
        #[allow(deprecated)]
        let previous =
            self.shared_read_depth
                .fetch_update(Ordering::Relaxed, Ordering::Relaxed, |depth| {
                    depth.checked_sub(1)
                });
        if previous == Ok(1) {
            *views = EpochCache::default();
        }
    }

    #[cfg(all(test, feature = "wasm"))]
    pub(crate) fn source_indexed(&self) -> bool {
        matches!(
            *self.source.lock().unwrap(),
            Some(identity::SourcePackage::Ready(_))
        )
    }

    /// Retains the package the stories were, or will be, seeded from.
    pub(crate) fn retain_source(&self, source: identity::SourcePackage) {
        let mut projection = self.projection.lock().unwrap();
        projection.reset_opening();
        self.save_story_states.lock().unwrap().clear();
        *self.headers_when_filled.lock().unwrap() = None;
        *self.prime_progress.lock().unwrap() = None;
        self.seeded_epoch.store(u64::MAX, Ordering::Relaxed);
        *self.media.lock().unwrap() = None;
        *self.source.lock().unwrap() = Some(source);
    }

    /// Records that the stories now hold exactly what seeding the retained source and its
    /// installed media writes, as a fresh seed of that package would.
    pub(crate) fn mark_seeded(&self) {
        self.save_story_states.lock().unwrap().clear();
        *self.prime_progress.lock().unwrap() = None;
        self.seeded_epoch
            .store(self.epoch.load(Ordering::Relaxed), Ordering::Relaxed);
    }

    #[cfg(test)]
    pub(crate) fn forget_seeding(&self) {
        self.save_story_states.lock().unwrap().clear();
        self.seeded_epoch.store(u64::MAX, Ordering::Relaxed);
    }

    /// Whether the replica holds nothing yet: no content, local or remote, and no deletions.
    pub(crate) fn holds_nothing(&self) -> bool {
        self.doc.transact().state_vector().is_empty()
    }

    /// Whether nothing has committed since [`Self::mark_seeded`] for the retained source.
    pub(crate) fn unchanged_since_seeded(&self) -> bool {
        let seeded = self.seeded_epoch.load(Ordering::Relaxed);
        seeded != u64::MAX && seeded == self.epoch.load(Ordering::Relaxed)
    }

    /// Keeps `media`, read from the retained package, as the table the
    /// stories' `media:{n}` image sources name.
    pub(crate) fn install_media(&self, media: docx_parse::media::MediaTable) {
        let mut projection = self.projection.lock().unwrap();
        self.save_story_states.lock().unwrap().clear();
        *self.media.lock().unwrap() = Some(Arc::new(media));
        projection.reset_opening();
    }

    /// The fingerprints of the `data:` image sources seeding wrote in place
    /// of `media:{n}` tokens; see [`media::MediaSources`].
    pub fn media_sources(&self) -> media::MediaSources {
        self.media_sources.lock().unwrap().clone()
    }

    /// Replaces the media sources, keeping the current ones when equal so
    /// what was lowered with them stays valid.
    pub(crate) fn set_media_sources(&self, sources: media::MediaSources) {
        let mut current = self.media_sources.lock().unwrap();
        if *current != sources {
            *current = sources;
        }
    }

    /// The separator notes as a yrs v1 update for replicas without the source.
    #[doc(hidden)]
    pub fn note_separator_state(&self) -> Result<Option<Arc<[u8]>>, String> {
        let Some(source) = self.source_metadata() else {
            return Ok(self.loaded_note_separator_state.lock().unwrap().clone());
        };
        let mut cache = self.source_note_separators.lock().unwrap();
        if cache
            .as_ref()
            .is_none_or(|cached| !Arc::ptr_eq(&cached.source, &source))
        {
            let state = Self::derive_note_separator_state(&source);
            *cache = Some(SourceNoteSeparators { source, state });
        }
        cache.as_ref().unwrap().state.clone()
    }

    fn derive_note_separator_state(
        source: &seed::SourceMetadata,
    ) -> Result<Option<Arc<[u8]>>, String> {
        fn replace_marks(value: &mut serde_json::Value) {
            if matches!(
                value.get("type").and_then(serde_json::Value::as_str),
                Some("separator" | "continuationSeparator")
            ) {
                *value = serde_json::json!({"type": "text", "text": "\u{200b}"});
            } else {
                match value {
                    serde_json::Value::Array(values) => values.iter_mut().for_each(replace_marks),
                    serde_json::Value::Object(values) => {
                        values.values_mut().for_each(replace_marks)
                    }
                    _ => {}
                }
            }
        }
        let mut stories = Vec::new();
        for kind in ["footnote", "endnote"] {
            if let Some(paragraphs) = source.read().note_separator_paragraphs.get(kind)
                && !paragraphs.is_empty()
            {
                let mut paragraphs = paragraphs.clone();
                paragraphs.iter_mut().for_each(replace_marks);
                stories.push((kind.to_owned(), paragraphs));
            }
        }
        if stories.is_empty() {
            return Ok(None);
        }
        let scratch = EditingDoc::new(0);
        seed::seed_blocks(
            &scratch,
            Some(source),
            &stories
                .iter()
                .map(|(kind, paragraphs)| (kind.clone(), paragraphs.as_slice()))
                .collect::<Vec<_>>(),
        )?;
        Ok(Some(scratch.encode_state_as_update_v1().into()))
    }

    #[cfg_attr(not(feature = "wasm"), allow(dead_code))]
    pub(crate) fn has_note_separator_state(&self, state: &[u8]) -> bool {
        self.loaded_note_separator_state
            .lock()
            .unwrap()
            .as_deref()
            .unwrap_or_default()
            == state
    }

    /// Replaces loaded separator notes, preserving their Arc when the bytes match.
    #[doc(hidden)]
    pub fn set_note_separator_state(&self, state: Option<Arc<[u8]>>) {
        let state = state.filter(|state| !state.is_empty());
        let mut current = self.loaded_note_separator_state.lock().unwrap();
        if current.as_deref() != state.as_deref() {
            *current = state;
        }
    }

    /// The media behind the `media:{n}` image sources of the stories seeded
    /// from the retained package, read from that package on first use.
    pub fn media_table(&self) -> Option<Arc<docx_parse::media::MediaTable>> {
        let mut media = self.media.lock().unwrap();
        if media.is_none() {
            let bytes = match self.source.lock().unwrap().as_ref()? {
                identity::SourcePackage::Pending(bytes, _) => bytes.clone(),
                identity::SourcePackage::Ready(index) => index.bytes(),
            };
            let package = ooxml_opc::RetainedPackage::from_bytes(bytes).ok()?;
            *media = Some(Arc::new(docx_parse::media::MediaTable::new(package).ok()?));
        }
        media.clone()
    }

    /// Retains the DOCX package another replica seeded this document from, so
    /// a replica hydrated from state resolves source and persisted anchors and
    /// reserves the package's paragraph IDs. Indexed on first identity use.
    pub fn retain_source_docx(&self, bytes: impl Into<Arc<[u8]>>) {
        let bytes: Arc<[u8]> = bytes.into();
        self.retain_source(identity::SourcePackage::Pending(bytes.into(), None));
    }

    /// Runs `f` over the identities this replica has seen, building them from
    /// `txn` on first use. `f` must not commit a transaction.
    pub(crate) fn with_seen<T: ReadTxn, R>(
        &self,
        txn: &T,
        f: impl FnOnce(&mut identity::Seen) -> R,
    ) -> R {
        let mut seen = self.seen.lock().unwrap();
        f(seen.get_or_insert_with(|| identity::Seen::scan(txn)))
    }

    pub(crate) fn seen_cell(&self) -> identity::SeenCell {
        Arc::clone(&self.seen)
    }

    /// Drops the seen identities after seeding wrote stories wholesale, so
    /// the next use rebuilds them from the seeded state.
    pub(crate) fn forget_seen(&self) {
        *self.seen.lock().unwrap() = None;
    }

    /// Runs `run` so that packages are read and written as this document's was read when it was
    /// opened.
    pub(crate) fn as_opened<R>(&self, run: impl FnOnce() -> R) -> R {
        let opened = match self.source.lock().unwrap().as_ref() {
            Some(identity::SourcePackage::Ready(index)) => Some(Arc::clone(index)),
            _ => None,
        };
        match opened {
            Some(index) => index.as_opened(run),
            None => run(),
        }
    }

    /// The retained package's identity index, built on first use.
    pub(crate) fn source_index(&self) -> Option<Arc<identity::SourceIndex>> {
        identity::source_index(&self.source)
    }

    /// Low-level access for the transport, awareness, and undo bridges. Attach undo through
    /// [`Self::undo_manager`] or [`crate::UndoSession::track`], or call [`Self::keep_deleted`]
    /// before attaching a raw yrs `UndoManager` or `after_transaction` observer here.
    /// Cached projections assume store changes commit through observed transactions.
    /// After a GC-only transaction, call `EditingDoc::invalidate_projections` to bump the epoch.
    pub fn yrs_doc(&self) -> &Doc {
        &self.doc
    }

    /// Adds an arbitrary story with one paragraph and its final pilcrow.
    ///
    /// The text insertion carries explicit `ins:null,del:null` attributes; it is never a bare yrs
    /// insertion. The returned ID belongs to the final pilcrow.
    pub fn create_story(
        &self,
        story_id: impl Into<StoryId>,
        initial_text: &str,
        p_style: &str,
        alignment: &str,
    ) -> EditResult<ParagraphId> {
        let para_id = self.next_id(&self.doc.transact());
        self.create_story_with_paragraph_id(story_id, para_id, initial_text, p_style, alignment)
    }

    pub(crate) fn create_empty_stories(&self, story_ids: &[String]) -> EditResult<()> {
        let mut txn = self.doc.transact_mut_with(self.client_id);
        let stories = txn
            .get_map(STORIES)
            .expect("stories root is declared by EditingDoc::new");
        for story_id in story_ids {
            let para_id = self.next_id(&txn);
            if story_id_taken(&stories, &txn, story_id) {
                return Err(EditError::StoryExists(story_id.clone()));
            }
            let story = insert_story(&mut txn, &stories, story_id.clone());
            let pilcrow = story.insert_embed_with_attributes(
                &mut txn,
                0,
                MapPrelim::default(),
                insertion_attrs(None, None),
            );
            write_pilcrow_properties(&pilcrow, &mut txn, &para_id, "Normal", "left");
        }
        Ok(())
    }

    /// Adds a one-paragraph story with a caller-supplied paragraph ID.
    pub fn create_story_with_paragraph_id(
        &self,
        story_id: impl Into<StoryId>,
        para_id: impl Into<ParagraphId>,
        initial_text: &str,
        p_style: &str,
        alignment: &str,
    ) -> EditResult<ParagraphId> {
        let story_id = story_id.into();
        let para_id = para_id.into();
        let mut txn = self.doc.transact_mut_with(self.client_id);
        let stories = txn
            .get_map(STORIES)
            .expect("stories root is declared by EditingDoc::new");
        if story_id_taken(&stories, &txn, &story_id) {
            return Err(EditError::StoryExists(story_id));
        }
        empty_cells::refuse_write(&txn, &story_id)?;
        let story = insert_story(&mut txn, &stories, story_id);
        if !initial_text.is_empty() {
            story.insert_with_attributes(&mut txn, 0, initial_text, insertion_attrs(None, None));
        }
        let at = story.len(&txn);
        let pilcrow = story.insert_embed_with_attributes(
            &mut txn,
            at,
            MapPrelim::default(),
            insertion_attrs(None, None),
        );
        write_pilcrow_properties(&pilcrow, &mut txn, &para_id, p_style, alignment);
        Ok(para_id)
    }

    /// Seeds a story and returns its paragraph IDs in document order.
    pub fn seed_story(
        &self,
        story_id: impl Into<StoryId>,
        paragraphs: &[SeedParagraph],
    ) -> OpResult<Vec<ParagraphId>> {
        if paragraphs.is_empty() {
            return Err(OpError::EmptyRange);
        }
        for paragraph in &paragraphs[1..] {
            ops::text::validate_text(&paragraph.text)?;
        }
        let story_id = story_id.into();
        let mut txn = self.doc.transact_mut_with(self.client_id);
        let stories = txn
            .get_map(STORIES)
            .expect("stories root is declared by EditingDoc::new");
        if story_id_taken(&stories, &txn, &story_id) {
            return Err(OpError::StoryExists(story_id));
        }
        empty_cells::refuse_write(&txn, &story_id)?;
        let story = insert_story(&mut txn, &stories, story_id);
        let mut deltas = Vec::with_capacity(paragraphs.len() * 2);
        let mut para_ids = Vec::with_capacity(paragraphs.len());
        let attrs = Box::new(insertion_attrs(None, None));
        for paragraph in paragraphs.iter() {
            if !paragraph.text.is_empty() {
                deltas.push(Delta::Inserted(
                    In::Any(Any::String(Arc::from(paragraph.text.as_str()))),
                    Some(attrs.clone()),
                ));
            }
            let para_id = self.next_id(&txn);
            deltas.push(Delta::Inserted(
                In::Map(MapPrelim::from_iter([
                    (KIND_KEY.to_owned(), Any::from(PILCROW_KIND)),
                    (PARA_ID.to_owned(), Any::from(para_id.as_str())),
                    ("pStyle".to_owned(), Any::from(paragraph.p_style.as_str())),
                    (
                        "alignment".to_owned(),
                        Any::from(paragraph.alignment.as_str()),
                    ),
                ])),
                Some(attrs.clone()),
            ));
            para_ids.push(para_id);
        }
        story.apply_delta(&mut txn, deltas);
        Ok(para_ids)
    }

    /// Removes one complete story from the document.
    pub fn delete_story(&self, story_id: &str) -> EditResult<()> {
        let mut txn = self.doc.transact_mut_with(self.client_id);
        let story = story_ref(&txn, story_id)?;
        self.mark_provenance_range(&txn, &story, 0, story.len(&txn));
        if self.keeps_deleted() {
            mark_story_removed(&mut txn, story_id);
        } else {
            txn.get_map(STORIES)
                .expect("stories root is declared by EditingDoc::new")
                .remove(&mut txn, story_id);
        }
        self.chunk_snapshots
            .lock()
            .unwrap()
            .entries
            .remove(story_id);
        Ok(())
    }

    /// Updates one independently-convergent property on the pilcrow identified by `para_id`.
    ///
    /// Arbitrary values leave room for `pPrIns`, `pPrDel`, `pPrChange`, and passive OOXML property
    /// bags. `paraId`, the paragraph's identity bindings and the embed discriminator are schema
    /// identity.
    pub fn set_paragraph_attr(
        &self,
        para_id: &str,
        key: impl Into<String>,
        value: Any,
    ) -> EditResult<()> {
        let key = key.into();
        if is_identity_key(&key) {
            return Err(EditError::ReservedParagraphKey(key));
        }
        let mut txn = self.doc.transact_mut_with(self.client_id);
        let stories = txn
            .get_map(STORIES)
            .expect("stories root is declared by EditingDoc::new");
        let found = crate::live_stories(&stories, &txn).find_map(|(story_id, value_ref)| {
            let Out::YText(story) = value_ref else {
                return None;
            };
            pilcrows(&story, &txn)
                .into_iter()
                .map(|(_, pilcrow)| pilcrow)
                .find(|pilcrow| map_string(pilcrow, &txn, PARA_ID).as_deref() == Some(para_id))
                .map(|pilcrow| (story_id.to_owned(), pilcrow))
        });
        let Some((story_id, pilcrow)) = found else {
            return Err(match empty_cells::empty_cell_of_paragraph(&txn, para_id) {
                Some(story) => EditError::CellHasNoStory(story.to_owned()),
                None => EditError::ParagraphNotFound(para_id.to_owned()),
            });
        };
        self.refuse_locked(&txn, &story_id)
            .map_err(|_| EditError::LockedSdt)?;
        identity::promote(self, &mut txn, &pilcrow);
        if key == "pStyle"
            && let Some(source) = self.source_metadata()
        {
            let previous = ops::paragraph::paragraph_formatting(&pilcrow, &txn);
            let styles = self.styles_in(&source, &story_id);
            ops::paragraph::follow_style(&mut txn, &pilcrow, &previous, Some(&value), &styles);
        }
        pilcrow.insert(&mut txn, key, value);
        Ok(())
    }

    /// Creates a side-map comment whose anchors are sticky positions, in one transaction.
    pub fn add_comment(
        &self,
        ranges: &[StoryRange],
        author: &str,
        date: &str,
        body: Any,
    ) -> EditResult<CommentId> {
        if ranges.is_empty() {
            return Err(EditError::InvalidComment(
                "at least one anchored range is required".into(),
            ));
        }
        for range in ranges {
            self.refuse_cell_write(&range.story)?;
        }
        let mut txn = self.doc.transact_mut_with(self.client_id);
        let comment_id = self.next_id(&txn);
        let mut anchors = Vec::with_capacity(ranges.len());
        for range in ranges {
            let len = range.len()?;
            let story = story_ref(&txn, &range.story)?;
            check_range(&story, &txn, range.start, len)?;
            let (from, to) = crate::ops::code_point_range(&story, &txn, range.start, range.end);
            let start = sticky_index(&story, &txn, from, Assoc::After).ok_or_else(|| {
                EditError::InvalidComment("start anchor could not be made".into())
            })?;
            let end = sticky_index(&story, &txn, to, Assoc::Before)
                .ok_or_else(|| EditError::InvalidComment("end anchor could not be made".into()))?;
            anchors.push(anchor_value(&range.story, &start, &end));
        }
        let comments = txn
            .get_map(COMMENTS)
            .expect("comments root is declared by EditingDoc::new");
        let comment = comments.insert(&mut txn, comment_id.as_str(), MapPrelim::default());
        comment.insert(&mut txn, "author", author);
        comment.insert(&mut txn, "date", date);
        comment.insert(&mut txn, "parentId", Any::Null);
        comment.insert(&mut txn, "done", false);
        comment.insert(&mut txn, "body", body);
        comment.insert(&mut txn, "anchors", Any::Array(Arc::from(anchors)));
        Ok(comment_id)
    }

    /// Replaces an existing comment's non-empty ranges, preserving all metadata.
    pub fn set_comment_ranges(&self, comment_id: &str, ranges: &[StoryRange]) -> EditResult<()> {
        if ranges.is_empty() {
            return Err(EditError::InvalidComment(
                "at least one anchored range is required".into(),
            ));
        }
        for range in ranges {
            self.refuse_cell_write(&range.story)?;
        }
        let mut txn = self.doc.transact_mut_with(self.client_id);
        let comments = txn.get_map(COMMENTS).expect("comments root is declared");
        let comment = comments
            .get(&txn, comment_id)
            .and_then(|value| value.cast::<MapRef>().ok())
            .ok_or_else(|| EditError::CommentNotFound(comment_id.to_owned()))?;
        let mut anchors = Vec::with_capacity(ranges.len());
        for range in ranges {
            let len = range.len()?;
            if len == 0 {
                return Err(EditError::InvalidComment(
                    "comment ranges must be non-empty".into(),
                ));
            }
            let story = story_ref(&txn, &range.story)?;
            check_range(&story, &txn, range.start, len)?;
            let (from, to) = crate::ops::code_point_range(&story, &txn, range.start, range.end);
            let start = sticky_index(&story, &txn, from, Assoc::After).ok_or_else(|| {
                EditError::InvalidComment("start anchor could not be made".into())
            })?;
            let end = sticky_index(&story, &txn, to, Assoc::Before)
                .ok_or_else(|| EditError::InvalidComment("end anchor could not be made".into()))?;
            anchors.push(anchor_value(&range.story, &start, &end));
        }
        comment.insert(&mut txn, "anchors", Any::Array(Arc::from(anchors)));
        comment_references::reconcile(&mut txn, &BTreeSet::from([comment_id.to_owned()]), true);
        Ok(())
    }

    pub fn update_comment_metadata(
        &self,
        comment_id: &str,
        patch: BTreeMap<String, Any>,
    ) -> EditResult<()> {
        self.write_comment_metadata(comment_id, patch, false)
    }

    pub(crate) fn seed_comment_metadata(
        &self,
        comment_id: &str,
        patch: BTreeMap<String, Any>,
    ) -> EditResult<()> {
        // Comment metadata is no story content, so stories seeded unchanged stay so.
        let seeded = self.unchanged_since_seeded();
        self.write_comment_metadata(comment_id, patch, true)?;
        if seeded {
            self.mark_seeded();
        }
        Ok(())
    }

    fn write_comment_metadata(
        &self,
        comment_id: &str,
        patch: BTreeMap<String, Any>,
        seed: bool,
    ) -> EditResult<()> {
        for (key, value) in &patch {
            let valid = match key.as_str() {
                "body" => true,
                "author" | "date" => matches!(value, Any::String(_)),
                "done" => matches!(value, Any::Bool(_)),
                "parentId" => matches!(value, Any::String(_) | Any::Null),
                _ => false,
            };
            if !valid {
                return Err(EditError::InvalidComment(format!(
                    "invalid metadata field {key}"
                )));
            }
        }
        let mut txn = self.doc.transact_mut_with(self.client_id);
        let comments = txn.get_map(COMMENTS).expect("comments root is declared");
        let comment = comments
            .get(&txn, comment_id)
            .and_then(|value| value.cast::<MapRef>().ok())
            .or_else(|| {
                seed.then(|| {
                    let comment = comments.insert(&mut txn, comment_id, MapPrelim::default());
                    comment.insert(&mut txn, "anchors", Any::Array(Arc::from([])));
                    comment
                })
            })
            .ok_or_else(|| EditError::CommentNotFound(comment_id.to_owned()))?;
        for (key, value) in patch {
            comment.insert(&mut txn, key, value);
        }
        Ok(())
    }

    pub fn comment_anchors(&self, comment_id: &str) -> EditResult<Vec<CommentAnchor>> {
        self.comment_anchors_in(&self.doc.transact(), comment_id)
    }

    fn comment_anchors_in<T: ReadTxn>(
        &self,
        txn: &T,
        comment_id: &str,
    ) -> EditResult<Vec<CommentAnchor>> {
        let anchors = self
            .comment_anchor_values(txn, comment_id)?
            .ok_or_else(|| EditError::InvalidComment("anchors must be an array".into()))?;
        anchors.iter().map(decode_anchor).collect()
    }

    fn comment_anchor_values<T: ReadTxn>(
        &self,
        txn: &T,
        comment_id: &str,
    ) -> EditResult<Option<Arc<[Any]>>> {
        let comments = txn
            .get_map(COMMENTS)
            .expect("comments root is declared by EditingDoc::new");
        let comment = comments
            .get(txn, comment_id)
            .and_then(|value| value.cast::<MapRef>().ok())
            .ok_or_else(|| EditError::CommentNotFound(comment_id.to_owned()))?;
        Ok(match comment.get(txn, "anchors") {
            Some(Out::Any(Any::Array(values))) => Some(values),
            _ => None,
        })
    }

    /// Resolves comment anchors for the current repaint.
    ///
    /// yrs follows an item's `redone` chain while undo/redo replaces deleted items, which is why
    /// the required undo test recovers the range. This is not an unlimited durability promise:
    /// `get_offset` returns `None` if the referenced tombstone has been garbage-collected, or if an
    /// importer rebuilds content with unrelated CRDT identities. UndoManager keeps its scoped
    /// deleted items from GC while they remain on an undo/redo stack.
    pub fn resolve_comment(&self, comment_id: &str) -> EditResult<Vec<ResolvedCommentAnchor>> {
        self.resolve_comment_in(&self.doc.transact(), comment_id)
    }

    /// [`Self::resolve_comment`] inside an open transaction, for many comments at one moment.
    pub(crate) fn resolve_comment_in<T: ReadTxn>(
        &self,
        txn: &T,
        comment_id: &str,
    ) -> EditResult<Vec<ResolvedCommentAnchor>> {
        self.comment_anchors_in(txn, comment_id)?
            .into_iter()
            .map(|anchor| resolve_comment_anchor(txn, anchor))
            .collect()
    }

    fn has_live_comment_anchor(&self, comment_id: &str) -> EditResult<bool> {
        let txn = self.doc.transact();
        let Some(anchors) = self.comment_anchor_values(&txn, comment_id)? else {
            return Ok(false);
        };
        Ok(anchors.iter().any(|value| {
            decode_anchor(value)
                .and_then(|anchor| resolve_comment_anchor(&txn, anchor))
                .is_ok()
        }))
    }

    /// Where each kept empty inline element of a live story sits now, by story, offset and source
    /// order. A deletion across one leaves it at the cut; undo follows its anchor to the restored
    /// content.
    pub fn resolve_raw_marks(&self) -> Vec<ResolvedRawMark> {
        let txn = self.doc.transact();
        self.resolve_raw_marks_in(&txn)
    }

    pub(crate) fn resolve_raw_marks_in<T: ReadTxn>(&self, txn: &T) -> Vec<ResolvedRawMark> {
        let Some(marks) = txn.get_map(RAW_INLINES) else {
            return Vec::new();
        };
        let mut resolved: Vec<ResolvedRawMark> = marks
            .iter(txn)
            .filter_map(|(_, value)| {
                let Out::Any(Any::Map(mark)) = value else {
                    return None;
                };
                let text = |key: &str| match mark.get(key) {
                    Some(Any::String(value)) => Some(value.to_string()),
                    _ => None,
                };
                let story = text("story")?;
                let xml = text("xml")?;
                let Some(Any::Buffer(at)) = mark.get("at") else {
                    return None;
                };
                let Some(Any::Number(ordinal)) = mark.get("ordinal") else {
                    return None;
                };
                story_ref(txn, &story).ok()?;
                let offset = sticky_offset(&StickyIndex::decode_v1(at).ok()?, txn)?.index;
                Some(ResolvedRawMark {
                    story,
                    offset,
                    ordinal: *ordinal as u32,
                    xml,
                })
            })
            .collect();
        resolved.sort_by(|left, right| {
            (&left.story, left.offset, left.ordinal).cmp(&(
                &right.story,
                right.offset,
                right.ordinal,
            ))
        });
        resolved
    }

    pub fn story_len(&self, story_id: &str) -> EditResult<u32> {
        let txn = self.doc.transact();
        match story_ref(&txn, story_id) {
            Ok(story) => Ok(story.len(&txn)),
            Err(EditError::CellHasNoStory(_)) => Ok(1),
            Err(error) => Err(error),
        }
    }

    pub(crate) fn has_notes(&self) -> bool {
        let revisions = self.story_revisions.lock().unwrap();
        revisions
            .live_projection_roots
            .keys()
            .any(|root| root.starts_with("fn:") || root.starts_with("en:"))
    }

    /// The story revision of the last commit that changed `story_id` by more
    /// than inserting plain text, if any did.
    pub(crate) fn story_mark(&self, story_id: &str) -> Option<u64> {
        self.story_revisions
            .lock()
            .unwrap()
            .marked
            .get(story_id)
            .copied()
    }

    /// The stories changed by more than inserting plain text after `since`.
    pub(crate) fn stories_marked_since(&self, since: u64) -> HashSet<String> {
        let revisions = self.story_revisions.lock().unwrap();
        if since >= revisions.current {
            return HashSet::new();
        }
        revisions
            .marked
            .iter()
            .filter(|(_, revision)| **revision > since)
            .map(|(story, _)| story.to_string())
            .collect()
    }

    /// The current story revision, and the stories that changed after `since`
    /// (created, edited, or deleted), sorted.
    pub fn stories_changed_since(&self, since: u64) -> (u64, Vec<String>) {
        let revisions = self.story_revisions.lock().unwrap();
        // Stamps never exceed `current`, and geometry reads ask this once per story.
        if since >= revisions.current {
            return (revisions.current, Vec::new());
        }
        let mut stories: Vec<String> = revisions
            .stamped
            .iter()
            .filter(|(_, revision)| **revision > since)
            .map(|(story, _)| story.to_string())
            .collect();
        stories.sort();
        (revisions.current, stories)
    }

    /// [`Self::story_segments`] split after each pilcrow into units.
    pub fn story_segment_units(&self, story_id: &str) -> EditResult<Vec<Vec<StorySegment>>> {
        Ok(split_segment_units(self.story_segments(story_id)?))
    }

    #[cfg_attr(not(feature = "wasm"), allow(dead_code))]
    pub(crate) fn story_segment_units_at(
        &self,
        story_id: &str,
        units: &[u32],
    ) -> Result<Vec<Vec<StorySegment>>, String> {
        let index = match self.segment_index(story_id) {
            Ok(index) => index,
            Err(EditError::CellHasNoStory(_)) => {
                return empty_cells::EmptyCell::new(story_id)
                    .doc()
                    .story_segment_units_at(story_id, units);
            }
            Err(error) => return Err(error.to_string()),
        };
        let indexed = index.segment_units().expect("formatted index built");
        let txn = self.doc.transact();
        units
            .iter()
            .map(|&unit| {
                let segments = indexed
                    .get(unit as usize)
                    .ok_or_else(|| format!("no segment unit {unit} in {story_id}"))?;
                Ok(segments
                    .iter()
                    .map(|(insert, attributes)| StorySegment {
                        content: segment_content(insert.clone(), &txn),
                        attributes: ordered_attrs(attributes.as_deref()),
                    })
                    .collect())
            })
            .collect()
    }

    pub fn story_segments(&self, story_id: &str) -> EditResult<Vec<StorySegment>> {
        let txn = self.doc.transact();
        self.story_segments_in(&txn, story_id)
    }

    pub(crate) fn story_segments_in<T: ReadTxn>(
        &self,
        txn: &T,
        story_id: &str,
    ) -> EditResult<Vec<StorySegment>> {
        self.work_counts
            .whole_story_reads
            .fetch_add(1, Ordering::Relaxed);
        self.story_segment_cursor_in(txn, story_id)?
            .next_chunk(txn, usize::MAX)
            .ok_or_else(|| EditError::StoryNotFound(story_id.to_owned()))
    }

    pub fn paragraph_segments(
        &self,
        story_id: &str,
        para_id: &str,
    ) -> EditResult<Option<Vec<StorySegment>>> {
        self.work_counts
            .paragraph_reads
            .fetch_add(1, Ordering::Relaxed);
        let txn = self.doc.transact();
        let (segments, paragraphs) = match self.formatted_story_indexes_in(story_id, &txn) {
            Ok(indexes) => indexes,
            Err(EditError::CellHasNoStory(_)) => {
                return empty_cells::EmptyCell::new(story_id)
                    .doc()
                    .paragraph_segments(story_id, para_id);
            }
            Err(error) => return Err(error),
        };
        let Some(slot) = paragraphs.para_slot(para_id) else {
            return Ok(None);
        };
        let units = segments
            .formatted_segment_units()
            .expect("formatted index built");
        Ok(Some(
            units[slot as usize]
                .iter()
                .map(|(insert, attrs)| StorySegment {
                    content: segment_content(insert.clone(), &txn),
                    attributes: ordered_attrs(attrs.as_deref()),
                })
                .collect(),
        ))
    }

    /// [`Self::story_segments_in`], read a chunk at a time from the story's diff.
    pub(crate) fn story_segment_cursor_in<T: ReadTxn>(
        &self,
        txn: &T,
        story_id: &str,
    ) -> EditResult<StorySegmentCursor> {
        let story = match story_ref(txn, story_id) {
            Ok(story) => story,
            Err(EditError::CellHasNoStory(_)) => {
                return empty_cells::EmptyCell::new(story_id)
                    .doc()
                    .story_segments(story_id)
                    .map(|segments| StorySegmentCursor::Segments(segments.into_iter()));
            }
            Err(error) => return Err(error),
        };
        Ok(StorySegmentCursor::Diffs(
            story
                .diff(txn, YChange::identity)
                .into_iter()
                .map(PendingSegment::new)
                .collect::<Vec<_>>()
                .into_iter(),
        ))
    }

    pub fn paragraphs(&self, story_id: &str) -> EditResult<Vec<ParagraphSnapshot>> {
        let mut paragraphs = Vec::new();
        let mut text = String::new();
        let mut page_numbers = Vec::new();
        for segment in self.story_segments(story_id)? {
            match segment.content {
                SegmentContent::Text(value) => text.push_str(&value),
                SegmentContent::Pilcrow(properties) => {
                    paragraphs.push(ParagraphSnapshot {
                        para_id: properties.para_id,
                        text: std::mem::take(&mut text),
                        properties: properties.values,
                        page_numbers: std::mem::take(&mut page_numbers),
                    });
                }
                SegmentContent::OtherEmbed { payload, .. } => {
                    if let Some(number) = search::linked_number(&payload) {
                        let start = text.encode_utf16().count() as u32;
                        text.push_str(number);
                        page_numbers.push([start, start + number.encode_utf16().count() as u32]);
                    }
                }
            }
        }
        Ok(paragraphs)
    }

    pub fn paragraph_mark_position(&self, para_id: &str) -> EditResult<Position> {
        let txn = self.doc.transact();
        let stories = txn
            .get_map(STORIES)
            .expect("stories root is declared by EditingDoc::new");
        for (story_id, value) in crate::live_stories(&stories, &txn) {
            let Out::YText(story) = value else {
                continue;
            };
            for (index, pilcrow) in pilcrows(&story, &txn) {
                if map_string(&pilcrow, &txn, PARA_ID).as_deref() == Some(para_id) {
                    return Ok(Position::new(story_id.to_string(), index));
                }
            }
        }
        match empty_cells::empty_cell_of_paragraph(&txn, para_id) {
            Some(story) => Ok(Position::new(story, 0)),
            None => Err(EditError::ParagraphNotFound(para_id.to_owned())),
        }
    }

    pub fn encode_state_as_update_v1(&self) -> Vec<u8> {
        deterministic::encode_state_as_update_v1(&self.doc.transact(), &StateVector::default())
    }

    pub fn encode_state_vector_v1(&self) -> Vec<u8> {
        self.doc.transact().state_vector().encode_v1()
    }

    /// Whether yrs holds remote structs or deletions whose dependencies have not arrived.
    pub fn holds_pending_update(&self) -> bool {
        let txn = self.doc.transact();
        txn.store().pending_update().is_some() || txn.store().pending_ds().is_some()
    }

    pub fn encode_diff_v1(&self, remote_state_vector: &[u8]) -> EditResult<Vec<u8>> {
        let state_vector = self.decode_remote_state_vector_v1(remote_state_vector)?;
        let txn = self.doc.transact();
        let update = deterministic::encode_diff_v1(&txn, &state_vector);
        self.bind_edit_provenance(&state_vector, &update);
        Ok(update)
    }

    /// [`Self::encode_diff_v1`] as ordered updates for a sync that must travel in bounded
    /// frames: the whole diff when it fits `max_chunk_bytes`, otherwise causally ordered struct
    /// updates followed by the delete set alone. Each fits the limit except one that carries a
    /// single larger struct.
    pub fn encode_diff_chunks_v1(
        &self,
        remote_state_vector: &[u8],
        max_chunk_bytes: usize,
    ) -> EditResult<Vec<Vec<u8>>> {
        if max_chunk_bytes == 0 {
            return Err(EditError::InvalidUpdate(
                "chunk limit must be positive".to_owned(),
            ));
        }
        let state_vector = self.decode_remote_state_vector_v1(remote_state_vector)?;
        Ok(update_chunks::encode_diff_chunks_v1(
            &self.doc.transact(),
            &state_vector,
            max_chunk_bytes,
        ))
    }

    /// Whether this session joined a document that `client` filled, from a file it holds itself.
    pub(crate) fn joined_as_seeded(&self, client: u64) -> bool {
        let clients = self.joined_seed_clients.get();
        client >= SEED_CLIENT_START && clients.is_some_and(|clients| clients.contains_key(&client))
    }

    fn decode_remote_state_vector_v1(&self, bytes: &[u8]) -> EditResult<StateVector> {
        if let Some(seed_clients) = self.joined_seed_clients.get() {
            update_chunks::validate_peer_state_vector(bytes, seed_clients)?;
        }
        StateVector::decode_v1(bytes)
            .map_err(|error| EditError::InvalidStateVector(error.to_string()))
    }

    fn decode_remote_update_v1(&self, bytes: &[u8]) -> EditResult<Update> {
        if let Some(seed_clients) = self.joined_seed_clients.get() {
            check_peer_update_size(bytes.len())?;
            update_chunks::validate_peer_update(
                bytes,
                seed_clients,
                self.client_id,
                self.own_clock(),
            )?;
        }
        decode_peer_update_v1(bytes)
    }

    /// Applies a peer's update, refusing one over [`MAX_UPDATE_BYTES`].
    pub fn apply_update_v1(&self, bytes: &[u8]) -> EditResult<()> {
        self.integrate_update(self.decode_remote_update_v1(bytes)?, UpdateOrigin::Remote)
    }

    /// Applies one sync's ordered updates in a single remote transaction, so identity and
    /// comment repair run once on the complete state. Each update is refused over
    /// [`MAX_UPDATE_BYTES`] before any is applied.
    pub fn apply_update_chunks_v1<B: AsRef<[u8]>>(&self, chunks: &[B]) -> EditResult<()> {
        let updates = chunks
            .iter()
            .map(|chunk| self.decode_remote_update_v1(chunk.as_ref()))
            .collect::<EditResult<Vec<_>>>()?;
        if let Some(seed_clients) = self.joined_seed_clients.get().filter(|_| chunks.len() > 1) {
            let whole = yrs::merge_updates_v1(chunks)
                .map_err(|error| EditError::InvalidUpdate(error.to_string()))?;
            update_chunks::validate_peer_update(
                &whole,
                seed_clients,
                self.client_id,
                self.own_clock(),
            )?;
        }
        self.integrate_updates(updates, UpdateOrigin::Remote)
    }

    /// Loads a whole document state, which the peer update cap does not cover.
    pub(crate) fn load_state_v1(&self, bytes: &[u8]) -> EditResult<()> {
        let update = Update::decode_v1(bytes)
            .map_err(|error| EditError::InvalidUpdate(error.to_string()))?;
        self.save_story_states.lock().unwrap().clear();
        self.clear_edit_provenance();
        self.integrate_updates_inner(vec![update], UpdateOrigin::Remote)
    }

    /// Applies an update, then repairs any paragraph identities it duplicated.
    pub(crate) fn integrate_update(&self, update: Update, origin: UpdateOrigin) -> EditResult<()> {
        self.integrate_updates(vec![update], origin)
    }

    /// Applies updates in order in one transaction, then repairs any paragraph identities
    /// they duplicated.
    fn integrate_updates(&self, updates: Vec<Update>, origin: UpdateOrigin) -> EditResult<()> {
        let _watch = self.watch_provenance(provenance::WatchKind::Unpaired);
        self.integrate_updates_inner(updates, origin)
    }

    fn integrate_updates_inner(
        &self,
        updates: Vec<Update>,
        origin: UpdateOrigin,
    ) -> EditResult<()> {
        let _host_edit = matches!(origin, UpdateOrigin::Host)
            .then(|| batch::HostEditGuard::new(&self.host_edit_depth));
        // Nobody can tell from an update whose edits it holds.
        self.set_own_layout(None);
        let watch = identity::IdentityWatch::new(self.yrs_doc());
        let reanchored = comment_references::CommentWatch::new(self);
        let own_clock = self.own_clock();
        let result = match origin {
            UpdateOrigin::Remote => {
                let mut integration = self.remote_deletions.integrate(self.doc.transact_mut());
                updates.into_iter().try_for_each(|update| {
                    integration.carry(update.delete_set());
                    integration.apply_update(update)
                })
            }
            UpdateOrigin::Local | UpdateOrigin::Host => {
                let mut txn = match origin {
                    UpdateOrigin::Local => self.doc.transact_mut_with(self.client_id),
                    UpdateOrigin::Host => self.doc.transact_mut_with(batch::HOST_ORIGIN),
                    UpdateOrigin::Remote => unreachable!(),
                };
                updates
                    .into_iter()
                    .try_for_each(|update| txn.apply_update(update))
            }
        };
        result.map_err(|error| EditError::InvalidUpdate(error.to_string()))?;
        if self.own_clock() > own_clock {
            self.ids.refloor();
        }
        if watch.changed() {
            drop(watch);
            self.repair_paragraph_identities();
        }
        let reanchored = reanchored.take();
        if !reanchored.is_empty() {
            let mut txn = self.transact_for(&EditCtx::system(""));
            comment_references::reconcile(&mut txn, &reanchored, false);
        }
        Ok(())
    }

    /// Subscribes `callback(update, remote)` to every committed transaction; `remote` is true when
    /// it had no local origin. A remote update whose integration also deleted formatting it did
    /// not carry is followed by a local delete-only update with those deletions, for peers.
    pub fn observe_update_v1<F>(&self, mut callback: F) -> Result<Subscription, TransactionAcqError>
    where
        F: FnMut(&[u8], bool) + 'static,
    {
        let remote_deletions = self.remote_deletions.clone();
        self.doc.observe_update_v1(move |txn, event| {
            let remote = txn.origin().is_none();
            callback(&event.update, remote);
            if !remote {
                return;
            }
            if let Some(residual) = remote_deletions.residual_update_v1(txn) {
                callback(&residual, false);
            }
        })
    }

    /// Applies an update as it is, without the identity repair [`Self::apply_update_v1`] runs.
    pub(crate) fn apply_verbatim_v1(&self, bytes: &[u8]) -> EditResult<()> {
        let update = Update::decode_v1(bytes)
            .map_err(|error| EditError::InvalidUpdate(error.to_string()))?;
        let _watch = self.watch_provenance(provenance::WatchKind::Recorded);
        let own_clock = self.own_clock();
        self.doc
            .transact_mut()
            .apply_update(update)
            .map_err(|error| EditError::InvalidUpdate(error.to_string()))?;
        if self.own_clock() > own_clock {
            self.ids.refloor();
        }
        Ok(())
    }

    /// A private replica of `state`, this document's committed state, that allocates identities
    /// as this document would: the same client id and key counter, the retained source index,
    /// and every key and Word paragraph ID this replica has seen, deleted ones included. It keeps
    /// deleted content when this replica does. What the fork allocates stays its own until its
    /// update is adopted.
    pub(crate) fn fork(&self, state: &[u8]) -> EditResult<Self> {
        let fork = Self::build(self.client_id, self.keeps_deleted());
        fork.apply_verbatim_v1(state)?;
        self.invalidate_fork_provenance(&fork);
        fork.ids.adopt(&self.ids);
        if let Some(index) = self.source_index() {
            fork.retain_source(identity::SourcePackage::Ready(index));
        }
        fork.set_own_layout(self.own_layout());
        {
            let (txn, forked) = (self.doc.transact(), fork.doc.transact());
            self.with_seen(&txn, |seen| {
                fork.with_seen(&forked, |copy| copy.inherit(seen));
            });
        }
        Ok(fork)
    }

    /// Applies a v1 update using this replica's local transaction origin.
    ///
    /// This is reserved for a local worker replica executing an edit on behalf
    /// of this document. Ordinary collaboration updates must continue through
    /// [`Self::apply_update_v1`] so local undo never captures remote work.
    pub fn apply_local_update_v1(&self, bytes: &[u8]) -> EditResult<()> {
        let update = Update::decode_v1(bytes)
            .map_err(|error| EditError::InvalidUpdate(error.to_string()))?;
        self.integrate_update(update, UpdateOrigin::Local)
    }

    /// Integrates another replica's host batch outside local undo history.
    pub fn apply_host_update_v1(&self, bytes: &[u8]) -> EditResult<()> {
        let update = Update::decode_v1(bytes)
            .map_err(|error| EditError::InvalidUpdate(error.to_string()))?;
        self.integrate_update(update, UpdateOrigin::Host)
    }

    fn next_id<T: ReadTxn>(&self, txn: &T) -> String {
        self.ids.draw(txn)
    }

    /// Draws the next ids as another session of this client does that holds this very state.
    pub(crate) fn continue_ids_from_state(&self) {
        self.ids.raise(u64::from(self.own_clock()));
    }

    fn own_clock(&self) -> u32 {
        self.doc
            .transact()
            .state_vector()
            .get(&self.doc.client_id())
    }
}

pub(crate) fn decode_peer_update_v1(bytes: &[u8]) -> EditResult<Update> {
    check_peer_update_size(bytes.len())?;
    Update::decode_v1(bytes).map_err(|error| EditError::InvalidUpdate(error.to_string()))
}

fn check_peer_update_size(len: usize) -> EditResult<()> {
    if len > MAX_UPDATE_BYTES {
        return Err(EditError::InvalidUpdate(format!(
            "update exceeds {MAX_UPDATE_BYTES} bytes"
        )));
    }
    Ok(())
}

/// The story `story_id`, or why it cannot be read or written: a cell that a table of a live
/// story names while its story is missing or removed is [`EditError::CellHasNoStory`], every
/// other absent story [`EditError::StoryNotFound`]. Every write resolves its story here first,
/// so such a cell refuses writes before anything changes.
fn story_ref<T: ReadTxn>(txn: &T, story_id: &str) -> EditResult<TextRef> {
    story_text(txn, story_id).ok_or_else(|| {
        if empty_cells::named_by_live_table(txn, story_id) {
            EditError::CellHasNoStory(story_id.to_owned())
        } else {
            EditError::StoryNotFound(story_id.to_owned())
        }
    })
}

/// The story `story_id` when it exists and is not removed. Callers that only skip an absent
/// story use this, so they never pay for the table scan [`story_ref`] classifies one with.
fn story_text<T: ReadTxn>(txn: &T, story_id: &str) -> Option<TextRef> {
    if story_is_removed(txn, story_id) {
        return None;
    }
    txn.get_map(STORIES)
        .and_then(|stories| stories.get(txn, story_id))
        .and_then(|value| value.cast::<TextRef>().ok())
}

fn story_is_removed<T: ReadTxn>(txn: &T, story_id: &str) -> bool {
    txn.get_map(REMOVED_STORIES)
        .is_some_and(|removed| removed.contains_key(txn, story_id))
}

fn mark_story_removed(txn: &mut yrs::TransactionMut<'_>, story_id: &str) {
    txn.get_map(REMOVED_STORIES)
        .expect("removed stories root is declared by EditingDoc::new")
        .insert(txn, story_id, true);
}

fn story_id_taken<T: ReadTxn>(stories: &MapRef, txn: &T, story_id: &str) -> bool {
    stories.contains_key(txn, story_id) && !story_is_removed(txn, story_id)
}

fn insert_story(
    txn: &mut yrs::TransactionMut<'_>,
    stories: &MapRef,
    story_id: impl Into<Arc<str>>,
) -> TextRef {
    let story_id = story_id.into();
    txn.get_map(REMOVED_STORIES)
        .expect("removed stories root is declared by EditingDoc::new")
        .remove(txn, &story_id);
    stories.insert(txn, story_id, TextPrelim::new(""))
}

fn live_stories<'a, T: ReadTxn>(
    stories: &'a MapRef,
    txn: &'a T,
) -> impl Iterator<Item = (&'a str, Out)> + 'a {
    let removed = txn.get_map(REMOVED_STORIES);
    stories.iter(txn).filter(move |(id, _)| {
        !removed
            .as_ref()
            .is_some_and(|removed| removed.contains_key(txn, id))
    })
}

fn check_position<T: ReadTxn>(story: &TextRef, txn: &T, index: u32) -> EditResult<()> {
    let len = story.len(txn);
    if index <= len {
        Ok(())
    } else {
        Err(EditError::OutOfBounds { index, len })
    }
}

fn check_range<T: ReadTxn>(story: &TextRef, txn: &T, start: u32, len: u32) -> EditResult<()> {
    let story_len = story.len(txn);
    if start.checked_add(len).is_some_and(|end| end <= story_len) {
        Ok(())
    } else {
        Err(EditError::OutOfBounds {
            index: start.saturating_add(len),
            len: story_len,
        })
    }
}

fn insertion_attrs(ins: Option<Any>, del: Option<Any>) -> Attrs {
    Attrs::from([
        (Arc::from(INS), ins.unwrap_or(Any::Null)),
        (Arc::from(DEL), del.unwrap_or(Any::Null)),
    ])
}

fn revision_value(id: &str, author: &Author) -> Any {
    Any::Map(Arc::new(HashMap::from([
        ("id".into(), Any::from(id)),
        ("author".into(), Any::from(author.name.as_str())),
        ("date".into(), Any::from(author.date.as_str())),
    ])))
}

fn write_pilcrow_properties(
    pilcrow: &MapRef,
    txn: &mut yrs::TransactionMut<'_>,
    para_id: &str,
    p_style: &str,
    alignment: &str,
) {
    pilcrow.insert(txn, KIND_KEY, PILCROW_KIND);
    pilcrow.insert(txn, PARA_ID, para_id);
    pilcrow.insert(txn, "pStyle", p_style);
    pilcrow.insert(txn, "alignment", alignment);
}

/// Pilcrow keys the schema manages: identity and the embed discriminator.
fn is_identity_key(key: &str) -> bool {
    matches!(
        key,
        PARA_ID
            | KIND_KEY
            | identity::OOXML_PARA_ID
            | identity::SOURCE_PARA_ID
            | identity::PARA_ORIGIN
    )
}

fn map_string<T: ReadTxn>(map: &MapRef, txn: &T, key: &str) -> Option<String> {
    match map.get(txn, key) {
        Some(Out::Any(Any::String(value))) => Some(value.to_string()),
        _ => None,
    }
}

fn is_pilcrow<T: ReadTxn>(map: &MapRef, txn: &T) -> bool {
    map_string(map, txn, KIND_KEY).as_deref() == Some(PILCROW_KIND)
}

fn pilcrows<T: ReadTxn>(story: &TextRef, txn: &T) -> Vec<(u32, MapRef)> {
    #[cfg(test)]
    PILCROW_DIFFS_BUILT.with(|built| built.set(built.get() + 1));
    let mut offset = 0;
    let mut result = Vec::new();
    for diff in story.diff(txn, YChange::identity) {
        let len = out_len(&diff.insert);
        if let Out::YMap(map) = diff.insert
            && is_pilcrow(&map, txn)
        {
            result.push((offset, map));
        }
        offset += len;
    }
    result
}

fn next_pilcrow<T: ReadTxn>(story: &TextRef, txn: &T, from: u32) -> Option<(u32, MapRef)> {
    let mut offset = 0;
    for diff in story.diff(txn, YChange::identity) {
        let len = out_len(&diff.insert);
        if offset >= from
            && let Out::YMap(map) = diff.insert
            && is_pilcrow(&map, txn)
        {
            return Some((offset, map));
        }
        offset += len;
    }
    None
}

fn out_len(value: &Out) -> u32 {
    match value {
        Out::Any(Any::String(value)) => value.encode_utf16().count() as u32,
        _ => 1,
    }
}

fn ordered_attrs(attrs: Option<&Attrs>) -> BTreeMap<String, Any> {
    attrs
        .into_iter()
        .flat_map(|attrs| attrs.iter())
        .map(|(key, value)| (key.to_string(), value.clone()))
        .collect()
}

#[cfg(test)]
thread_local! {
    pub(crate) static STORY_SEGMENTS_BUILT: std::cell::Cell<usize> = const { std::cell::Cell::new(0) };
    pub(crate) static STORY_INDEX_UNITS_BUILT: std::cell::Cell<usize> = const { std::cell::Cell::new(0) };
    pub(crate) static SNAPSHOT_CHUNKS_BUILT: std::cell::Cell<usize> = const { std::cell::Cell::new(0) };
    pub(crate) static SNAPSHOT_DIFFS_BUILT: std::cell::Cell<usize> = const { std::cell::Cell::new(0) };
    pub(crate) static PILCROW_DIFFS_BUILT: std::cell::Cell<usize> = const { std::cell::Cell::new(0) };
    pub(crate) static TABLE_MEMBERSHIP_STORIES_SCANNED: std::cell::Cell<usize> = const { std::cell::Cell::new(0) };
}

fn segment_content<T: ReadTxn>(value: Out, txn: &T) -> SegmentContent {
    #[cfg(test)]
    STORY_SEGMENTS_BUILT.with(|built| built.set(built.get() + 1));
    match value {
        Out::Any(Any::String(value)) => SegmentContent::Text(value.to_string()),
        Out::YMap(map) if is_pilcrow(&map, txn) => {
            let para_id = map_string(&map, txn, PARA_ID).unwrap_or_default();
            let values = map
                .iter(txn)
                .filter_map(|(key, value)| {
                    if is_identity_key(key) {
                        return None;
                    }
                    let Out::Any(value) = value else {
                        return None;
                    };
                    Some((key.to_string(), value))
                })
                .collect();
            SegmentContent::Pilcrow(ParagraphProperties { para_id, values })
        }
        Out::YMap(map) => SegmentContent::OtherEmbed {
            kind: map_string(&map, txn, KIND_KEY).unwrap_or_default(),
            payload: embed_payload(&map, txn),
        },
        _ => SegmentContent::OtherEmbed {
            kind: String::new(),
            payload: BTreeMap::new(),
        },
    }
}

/// An embed's plain values other than its kind: a story segment's `payload`.
pub(crate) fn embed_payload<T: ReadTxn>(map: &MapRef, txn: &T) -> BTreeMap<String, Any> {
    map.iter(txn)
        .filter_map(|(key, value)| {
            if key == KIND_KEY {
                return None;
            }
            let Out::Any(value) = value else {
                return None;
            };
            Some((key.to_string(), value))
        })
        .collect()
}

fn anchor_value(story: &str, start: &StickyIndex, end: &StickyIndex) -> Any {
    Any::Map(Arc::new(HashMap::from([
        ("story".into(), Any::from(story)),
        ("start".into(), Any::from(start.encode_v1())),
        ("end".into(), Any::from(end.encode_v1())),
    ])))
}

fn raw_mark_value(story: &str, at: &StickyIndex, ordinal: u32, xml: &str) -> Any {
    Any::Map(Arc::new(HashMap::from([
        ("story".into(), Any::from(story)),
        ("at".into(), Any::from(at.encode_v1())),
        ("ordinal".into(), Any::Number(f64::from(ordinal))),
        ("xml".into(), Any::from(xml)),
    ])))
}

fn decode_anchor(value: &Any) -> EditResult<CommentAnchor> {
    let Any::Map(value) = value else {
        return Err(EditError::InvalidComment("anchor must be a map".into()));
    };
    let story = match value.get("story") {
        Some(Any::String(story)) => story.to_string(),
        _ => return Err(EditError::InvalidComment("anchor story is missing".into())),
    };
    let decode_sticky = |key: &str| -> EditResult<StickyIndex> {
        let Some(Any::Buffer(bytes)) = value.get(key) else {
            return Err(EditError::InvalidComment(format!(
                "anchor {key} is missing"
            )));
        };
        StickyIndex::decode_v1(bytes).map_err(|error| EditError::InvalidComment(error.to_string()))
    };
    Ok(CommentAnchor {
        story,
        start: decode_sticky("start")?,
        end: decode_sticky("end")?,
    })
}

fn resolve_comment_anchor<T: ReadTxn>(
    txn: &T,
    anchor: CommentAnchor,
) -> EditResult<ResolvedCommentAnchor> {
    match story_ref(txn, &anchor.story) {
        Ok(_) => {}
        Err(EditError::CellHasNoStory(_)) => {
            return Ok(ResolvedCommentAnchor {
                story: anchor.story,
                start: 0,
                end: 0,
            });
        }
        Err(error) => return Err(error),
    }
    let start = sticky_offset(&anchor.start, txn)
        .ok_or_else(|| EditError::InvalidComment("start anchor no longer resolves".into()))?;
    let end = sticky_offset(&anchor.end, txn)
        .ok_or_else(|| EditError::InvalidComment("end anchor no longer resolves".into()))?;
    Ok(ResolvedCommentAnchor {
        story: anchor.story,
        start: start.index,
        end: end.index,
    })
}

#[cfg(test)]
mod tests {
    use super::*;
    use yrs::IndexedSequence;
    use yrs::types::ToJson;

    const DATE: &str = "2026-07-13T12:00:00Z";

    #[test]
    fn this_workspace_builds_with_the_yrs_that_keeps_formatting_before_types() {
        let doc = Doc::with_client_id(1);
        doc.keep_formatting_before_types(true);
        let text = doc.get_or_insert_text("text");
        let mut txn = doc.transact_mut();
        text.insert(&mut txn, 0, "abc");
        text.insert_embed(&mut txn, 2, MapPrelim::default());
        let [italic, bold] =
            ["italic", "bold"].map(|key| Attrs::from([(Arc::from(key), Any::from(true))]));
        text.format(&mut txn, 0, 1, italic);
        text.format(&mut txn, 1, 2, bold.clone());
        text.remove_range(&mut txn, 1, 1);
        let diff = text.diff(&txn, YChange::identity);
        let map = diff.iter().find(|part| matches!(part.insert, Out::YMap(_)));
        assert_eq!(map.unwrap().attributes.as_deref(), Some(&bold));
    }

    #[test]
    fn replicas_without_undo_collect_what_yrs_gc_collects() {
        use yrs::WriteTxn;

        let replica = EditingDoc::new(7);
        let mut options = Options::with_client_id(ClientID::new(7));
        options.offset_kind = OffsetKind::Utf16;
        let collected = Doc::with_options(options);
        let state = |doc: &Doc| {
            doc.transact()
                .encode_state_as_update_v1(&StateVector::default())
        };
        let streams = [replica.yrs_doc(), &collected].map(|doc| {
            let sent = Arc::new(Mutex::new(Vec::new()));
            let sink = Arc::clone(&sent);
            let sub = doc
                .observe_update_v1(move |_, event| sink.lock().unwrap().push(event.update.clone()))
                .unwrap();
            (sent, sub)
        });
        let each = |edit: &dyn Fn(&mut yrs::TransactionMut)| {
            for doc in [replica.yrs_doc(), &collected] {
                edit(&mut doc.transact_mut());
            }
            assert_eq!(state(replica.yrs_doc()), state(&collected));
            let [sent, expected] = &streams;
            assert_eq!(*sent.0.lock().unwrap(), *expected.0.lock().unwrap());
        };
        let text = |txn: &yrs::TransactionMut, key: &str| -> TextRef {
            txn.get_map("gc")
                .unwrap()
                .get(txn, key)
                .unwrap()
                .cast()
                .unwrap()
        };
        each(&|txn| {
            let root = txn.get_or_insert_map("gc");
            root.insert(txn, "a", TextPrelim::new("Alpha beta gamma"));
            root.insert(txn, "b", TextPrelim::new("Delta"));
        });
        each(&|txn| text(txn, "a").remove_range(txn, 0, 6));
        each(&|txn| {
            let italic = HashMap::from([("italic".into(), Any::Bool(true))]);
            text(txn, "a").format(txn, 0, 4, italic);
        });
        each(&|txn| {
            let a = text(txn, "a");
            a.insert(txn, 0, "Zeta ");
            a.remove_range(txn, 1, 3);
            let root = txn.get_map("gc").unwrap();
            root.insert(txn, "c", TextPrelim::new("Eta"));
            root.remove(txn, "c");
        });
        each(&|txn| {
            txn.get_map("gc").unwrap().remove(txn, "b");
        });
        let peer = Doc::with_client_id(8);
        peer.transact_mut()
            .apply_update(Update::decode_v1(&state(&collected)).unwrap())
            .unwrap();
        let known = collected.transact().state_vector();
        {
            let mut txn = peer.transact_mut();
            text(&txn, "a").remove_range(&mut txn, 2, 3);
        }
        let diff = peer.transact().encode_state_as_update_v1(&known);
        each(&|txn| {
            txn.apply_update(Update::decode_v1(&diff).unwrap()).unwrap();
        });
        assert_eq!(streams[0].0.lock().unwrap().len(), 6);
    }

    fn local(author: &str) -> EditCtx {
        EditCtx::local(author, DATE)
    }

    fn suggesting(author: &str) -> EditCtx {
        EditCtx::local(author, DATE).suggesting()
    }

    fn seed(text: &str) -> EditingDoc {
        let doc = EditingDoc::new(100);
        doc.create_story("body", text, "Normal", "left").unwrap();
        // The same schema primitive backs a second story; body ops must never cross this boundary.
        doc.create_story("header:rId7", "Header", "Header", "center")
            .unwrap();
        doc
    }

    #[test]
    fn epoch_cache_serves_only_the_current_epoch() {
        let mut cache = EpochCache::default();
        cache.insert("body", 1, Arc::new(1));
        cache.insert("hdr", 1, Arc::new(2));
        assert_eq!(cache.get("body", 1).as_deref(), Some(&1));
        assert_eq!(cache.get("body", 2), None);
        cache.insert("body", 2, Arc::new(3));
        assert_eq!(
            cache.get("hdr", 2),
            None,
            "a newer epoch drops the older values"
        );
        cache.insert("hdr", 1, Arc::new(4));
        assert_eq!(
            cache.get("hdr", 2),
            None,
            "a value built before a commit is not kept"
        );
        assert_eq!(cache.entries.len(), 1);
    }

    #[test]
    fn epoch_cache_takes_only_the_current_epoch() {
        let mut cache = EpochCache::default();
        cache.insert("body", 1, Arc::new(1));
        assert_eq!(cache.take("body", 0), None);
        assert_eq!(cache.take("body", 2), None);
        assert_eq!(cache.get("body", 1).as_deref(), Some(&1));
        assert_eq!(cache.take("body", 1).as_deref(), Some(&1));
        assert_eq!(cache.get("body", 1), None);
        assert_eq!(cache.take("body", 1), None);
    }

    #[test]
    fn peer_updates_over_the_size_cap_are_refused() {
        let (a, b) = peers("one two", 1, 2);
        a.insert_text(
            &local("A"),
            Position::new("body", 3),
            "!",
            FormatPolicy::Plain,
        )
        .unwrap();
        let update = a.encode_state_as_update_v1();
        let mut oversized = update.clone();
        oversized.resize(MAX_UPDATE_BYTES + 1, 0);
        let before = b.encode_state_as_update_v1();

        let error = b.apply_update_v1(&oversized).unwrap_err();
        assert_eq!(
            error,
            EditError::InvalidUpdate(format!("update exceeds {MAX_UPDATE_BYTES} bytes"))
        );
        assert!(presence::apply_update_with_typing_inference(&b, &oversized).is_err());
        assert_eq!(b.encode_state_as_update_v1(), before);

        b.apply_update_v1(&update).unwrap();
        assert_eq!(b.encode_state_vector_v1(), a.encode_state_vector_v1());

        let loaded = EditingDoc::new(3);
        loaded.load_state_v1(&oversized).unwrap();
        assert_eq!(loaded.encode_state_vector_v1(), a.encode_state_vector_v1());
    }

    #[test]
    fn story_revisions_report_each_change_once_and_keep_older_readers_whole() {
        let (a, b) = peers("one two", 1, 2);
        let mut undo = a.undo_manager();
        let (start, _) = a.stories_changed_since(0);
        a.insert_text(
            &local("A"),
            Position::new("body", 3),
            "!",
            FormatPolicy::Plain,
        )
        .unwrap();
        let (edited, stories) = a.stories_changed_since(start);
        assert_eq!(stories, ["body"], "a local edit");
        assert_eq!(a.stories_changed_since(edited), (edited, Vec::new()));
        assert!(undo.undo());
        let (undone, stories) = a.stories_changed_since(edited);
        assert!(undone > edited);
        assert_eq!(stories, ["body"], "an undo");
        assert_eq!(a.stories_changed_since(undone), (undone, Vec::new()));
        assert_eq!(
            a.stories_changed_since(start).1,
            ["body"],
            "an older reader"
        );
        assert_eq!(a.stories_changed_since(undone + 1), (undone, Vec::new()));
        let (before, _) = b.stories_changed_since(0);
        b.apply_update_v1(&a.encode_state_as_update_v1()).unwrap();
        let (after, stories) = b.stories_changed_since(before);
        assert!(after > before);
        assert_eq!(stories, ["body"], "a collaboration update");
        assert_eq!(b.stories_changed_since(after), (after, Vec::new()));
        assert_eq!(b.stories_changed_since(0).1, ["body", "header:rId7"]);
    }

    #[test]
    fn story_revisions_name_the_stories_each_change_touched() {
        let (a, b) = peers("one two", 1, 2);
        let (since, stories) = b.stories_changed_since(0);
        assert_eq!(stories, ["body", "header:rId7"]);
        assert_eq!(b.stories_changed_since(since).1, Vec::<String>::new());

        a.insert_text(
            &local("A"),
            Position::new("body", 3),
            "!",
            FormatPolicy::Plain,
        )
        .unwrap();
        b.apply_update_v1(&a.encode_state_as_update_v1()).unwrap();
        let (since, stories) = b.stories_changed_since(since);
        assert_eq!(stories, ["body"], "a remote text edit");

        let header = b.paragraphs("header:rId7").unwrap()[0].para_id.clone();
        b.set_paragraph_attr(&header, "keepNext", Any::Bool(true))
            .unwrap();
        let (since, stories) = b.stories_changed_since(since);
        assert_eq!(stories, ["header:rId7"], "a pilcrow property");

        b.create_story("fn:1", "note", "Normal", "left").unwrap();
        b.delete_story("header:rId7").unwrap();
        let (_, stories) = b.stories_changed_since(since);
        assert_eq!(
            stories,
            ["fn:1", "header:rId7"],
            "created and deleted stories"
        );
    }

    /// `(structure, table_structure)` of `doc`.
    fn structure_revisions(doc: &EditingDoc) -> (u64, u64) {
        let revisions = doc.story_revisions.lock().unwrap();
        (revisions.structure, revisions.table_structure)
    }

    #[test]
    fn table_structure_revision_survives_text_deleted_inside_a_paragraph() {
        let core = crate::session::EditSessionCore::new(5, crate::session::Host::deterministic());
        let doc = core.engine.doc();
        doc.create_story("body", "Before", "Normal", "left")
            .unwrap();
        let table = doc
            .insert_table(&local("A"), Position::new("body", 0), 1, 2)
            .unwrap();
        let cell = table.created_story_ids[0].clone();
        let para = doc.paragraphs(&cell).unwrap()[0].para_id.clone();
        core.insert_text(&cell, &para, 0, "abcdef", None, None)
            .unwrap();
        let mut seen = std::collections::HashSet::new();
        let (structure, tables) = structure_revisions(doc);
        seen.insert(tables);
        let unchanged = |edit: &str, structure: &mut u64| {
            let (now, now_tables) = structure_revisions(doc);
            assert!(
                now > *structure,
                "{edit} still changes the structure revision"
            );
            assert_eq!(
                now_tables, tables,
                "{edit} keeps the table structure revision"
            );
            *structure = now;
        };
        let mut structure = structure;
        core.delete_range(&cell, &para, 5, &para, 6, None, None)
            .unwrap();
        unchanged("a backspace", &mut structure);
        core.delete_range(&cell, &para, 1, &para, 3, None, None)
            .unwrap();
        unchanged("a selection delete", &mut structure);
        core.replace_range(&cell, &para, 0, &para, 1, "가나", None, None)
            .unwrap();
        unchanged("a composition step", &mut structure);
        core.replace_range(&cell, &para, 0, &para, 2, "한", None, None)
            .unwrap();
        unchanged("a composition replacing its own text", &mut structure);
        core.edit_text_resident(&cell, &para, 0, &para, 1, None)
            .unwrap();
        unchanged("a resident delete", &mut structure);
        assert_eq!(doc.paragraphs(&cell).unwrap()[0].text, "de");

        let mut changed = |edit: &str, apply: &dyn Fn()| {
            apply();
            let (_, now) = structure_revisions(doc);
            assert!(
                seen.insert(now),
                "{edit} gives a new table structure revision"
            );
        };
        changed("a delete without proof", &|| {
            let at = doc
                .paragraph_index(&cell)
                .unwrap()
                .para_span(&para)
                .unwrap()
                .0;
            doc.delete_range(&local(""), StoryRange::new(&cell, at + 1, at + 2))
                .unwrap();
        });
        changed("a paragraph break", &|| {
            core.split_paragraph(&cell, &para, 0, None, None).unwrap();
        });
        changed("a paragraph merge inside the cell", &|| {
            let paragraphs = doc.paragraphs(&cell).unwrap();
            let (first, second) = (&paragraphs[0].para_id, &paragraphs[1].para_id);
            core.delete_range(&cell, first, 0, second, 0, None, None)
                .unwrap();
        });
        changed("an inserted row", &|| {
            let at = crate::ops::table::CellLoc {
                story: "body".into(),
                table_index: 0,
                row: 0,
                column: 0,
            };
            doc.insert_row(&local(""), &at, false).unwrap();
        });
        changed("a deleted table embed", &|| {
            doc.delete_range(&local(""), StoryRange::new("body", 0, 1))
                .unwrap();
        });
        let (_, tables) = structure_revisions(doc);

        let peer = EditingDoc::new(6);
        peer.apply_update_v1(&doc.encode_state_as_update_v1())
            .unwrap();
        let before = peer.encode_state_vector_v1();
        let peer_tables = structure_revisions(&peer).1;
        let para = doc.paragraphs("body").unwrap()[0].para_id.clone();
        core.delete_range("body", &para, 0, &para, 1, None, None)
            .unwrap();
        assert_eq!(structure_revisions(doc).1, tables, "a local backspace");
        peer.apply_update_v1(&doc.encode_diff_v1(&before).unwrap())
            .unwrap();
        assert_ne!(
            structure_revisions(&peer).1,
            peer_tables,
            "a remote delete is not proved to be text"
        );
    }

    #[test]
    fn segment_units_split_a_story_after_each_pilcrow() {
        let doc = seed("alpha beta");
        doc.split_paragraph(&local("A"), Position::new("body", 5), None)
            .unwrap();
        let units = doc.story_segment_units("body").unwrap();
        assert_eq!(units.len(), 2);
        assert_eq!(units.concat(), doc.story_segments("body").unwrap());

        doc.insert_text(
            &local("A"),
            Position::new("body", 8),
            "x",
            FormatPolicy::Plain,
        )
        .unwrap();
        let edited = doc.story_segment_units("body").unwrap();
        let digest = |unit: &[StorySegment]| segments_digest(unit);
        assert_eq!(
            digest(&edited[0]),
            digest(&units[0]),
            "an untouched paragraph"
        );
        assert_ne!(digest(&edited[1]), digest(&units[1]));
        assert_eq!(
            digest(&doc.story_segment_units("header:rId7").unwrap()[0]),
            digest(
                &seed("alpha beta")
                    .story_segment_units("header:rId7")
                    .unwrap()[0]
            ),
            "equal content, equal digest"
        );
    }

    fn peers(text: &str, a_id: u64, b_id: u64) -> (EditingDoc, EditingDoc) {
        let baseline = seed(text);
        let update = baseline.encode_state_as_update_v1();
        let a = EditingDoc::new(a_id);
        let b = EditingDoc::new(b_id);
        a.apply_update_v1(&update).unwrap();
        b.apply_update_v1(&update).unwrap();
        (a, b)
    }

    fn sync(a: &EditingDoc, b: &EditingDoc) {
        let from_a = a.encode_state_as_update_v1();
        let from_b = b.encode_state_as_update_v1();
        a.apply_update_v1(&from_b).unwrap();
        b.apply_update_v1(&from_a).unwrap();
    }

    fn resolved(doc: &EditingDoc, comment_id: &str) -> ResolvedCommentAnchor {
        doc.resolve_comment(comment_id).unwrap().remove(0)
    }

    fn marker_attributes(doc: &EditingDoc, marker: &str) -> BTreeMap<String, Any> {
        doc.story_segments("body")
            .unwrap()
            .into_iter()
            .find_map(|segment| match segment.content {
                SegmentContent::Text(value) if value.contains(marker) => Some(segment.attributes),
                _ => None,
            })
            .unwrap_or_else(|| panic!("marker {marker:?} was not found"))
    }

    fn revision_author(attributes: &BTreeMap<String, Any>, key: &str) -> Option<String> {
        let Any::Map(revision) = attributes.get(key)? else {
            return None;
        };
        let Any::String(author) = revision.get("author")? else {
            return None;
        };
        Some(author.to_string())
    }

    fn seed_paragraph(text: &str) -> SeedParagraph {
        SeedParagraph {
            text: text.to_owned(),
            p_style: "Normal".to_owned(),
            alignment: "left".to_owned(),
        }
    }

    fn comment_across_stories(doc: &EditingDoc) -> CommentId {
        doc.add_comment(
            &[StoryRange::new(HEADER, 0, 4), StoryRange::new("body", 0, 5)],
            "Ada",
            DATE,
            Any::from("Check both"),
        )
        .unwrap()
    }

    #[test]
    fn resolve_comment_fails_when_one_of_two_stories_is_removed() {
        let doc = seed("Alpha beta");
        let id = comment_across_stories(&doc);
        assert_eq!(doc.resolve_comment(&id).unwrap().len(), 2);
        doc.delete_story(HEADER).unwrap();
        assert_eq!(
            doc.resolve_comment(&id),
            Err(EditError::StoryNotFound(HEADER.into()))
        );
    }

    #[test]
    fn comment_is_live_until_its_last_story_is_removed() {
        let doc = seed("Alpha beta");
        let id = comment_across_stories(&doc);
        doc.delete_story(HEADER).unwrap();
        assert!(doc.has_live_comment_anchor(&id).unwrap());
        doc.delete_story("body").unwrap();
        assert!(!doc.has_live_comment_anchor(&id).unwrap());
        assert_eq!(
            doc.has_live_comment_anchor("missing"),
            Err(EditError::CommentNotFound("missing".into()))
        );
    }

    #[test]
    fn listed_comments_stand_where_each_one_is_found_alone() {
        let doc = seed("One two three");
        let ctx = EditCtx::local("Ada", DATE);
        for index in [3, 3, 8] {
            doc.split_paragraph(&ctx, Position::new("body", index), None)
                .unwrap();
        }
        for (story, len) in [("body", 16), (HEADER, 6)] {
            for start in 0..len {
                for end in start + 1..=len {
                    let range = StoryRange::new(story, start, end);
                    doc.add_comment(&[range], "Ada", DATE, Any::Null).unwrap();
                }
            }
        }
        comment_across_stories(&doc);
        let agree = |count: usize| {
            PILCROW_DIFFS_BUILT.set(0);
            let listed = doc.list_comments().unwrap();
            assert_eq!(PILCROW_DIFFS_BUILT.get(), 2, "one walk for each story");
            assert_eq!(listed.len(), count);
            for comment in listed {
                let alone: Vec<_> = doc
                    .resolve_comment(&comment.id)
                    .unwrap()
                    .into_iter()
                    .map(|anchor| StoryRange::new(anchor.story, anchor.start, anchor.end))
                    .map(|range| doc.loc_range_of(&range).unwrap())
                    .collect();
                assert_eq!(comment.ranges, alone, "comment {}", comment.id);
            }
        };
        let count = 16 * 17 / 2 + 6 * 7 / 2 + 1;
        agree(count);
        doc.delete_range(&ctx, StoryRange::new("body", 2, 9))
            .unwrap();
        agree(count);
    }

    #[test]
    fn comment_metadata_preserves_anchors_and_history() {
        let doc = seed("Alpha beta");
        let id = doc
            .add_comment(
                &[StoryRange::new("body", 0, 5)],
                "Ada",
                DATE,
                Any::from("Before"),
            )
            .unwrap();
        let before = doc.resolve_comment(&id).unwrap();
        let mut undo = doc.undo_manager();
        doc.update_comment_metadata(
            &id,
            BTreeMap::from([
                ("body".into(), Any::from("After")),
                ("done".into(), Any::Bool(true)),
            ]),
        )
        .unwrap();
        assert_eq!(doc.resolve_comment(&id).unwrap(), before);
        let read = || {
            doc.list_comments()
                .unwrap()
                .into_iter()
                .find(|c| c.id == id)
                .unwrap()
        };
        assert_eq!(read().body, Any::from("After"));
        assert!(read().done);
        assert!(undo.undo());
        assert_eq!(read().body, Any::from("Before"));
        assert!(undo.redo());
        assert!(read().done);
        assert!(
            doc.update_comment_metadata(
                &id,
                BTreeMap::from([
                    ("body".into(), Any::from("Invalid")),
                    ("anchors".into(), Any::Null),
                ])
            )
            .is_err()
        );
        assert_eq!(read().body, Any::from("After"));
        assert!(
            doc.update_comment_metadata("missing", BTreeMap::new())
                .is_err()
        );
    }

    #[test]
    fn comment_reanchoring_survives_whole_text_replacement_history() {
        let doc = EditingDoc::new(801);
        doc.create_story("body", "Antes achado depois", "Normal", "left")
            .unwrap();
        let id = doc
            .add_comment(
                &[StoryRange::new("body", 6, 12)],
                "Ada",
                DATE,
                Any::from("Review body"),
            )
            .unwrap();
        let mut undo = doc.undo_manager();
        doc.replace_range(
            &local("Ada"),
            StoryRange::new("body", 0, 19),
            "Novo achado fim",
        )
        .unwrap();
        doc.set_comment_ranges(&id, &[StoryRange::new("body", 5, 11)])
            .unwrap();
        for _ in 0..3 {
            let anchor = resolved(&doc, &id);
            assert_eq!((anchor.start, anchor.end), (5, 11));
            assert!(undo.undo());
            let anchor = resolved(&doc, &id);
            assert_eq!((anchor.start, anchor.end), (6, 12));
            assert!(undo.redo());
        }
    }

    #[test]
    fn comment_reanchoring_preserves_unicode_in_history() {
        let doc = EditingDoc::new(802);
        doc.create_story("body", "Antes 🦀 depois", "Normal", "left")
            .unwrap();
        let id = doc
            .add_comment(
                &[StoryRange::new("body", 6, 8)],
                "Ada",
                DATE,
                Any::from("Review body"),
            )
            .unwrap();
        let mut undo = doc.undo_manager();
        doc.replace_range(&local("Ada"), StoryRange::new("body", 0, 15), "Novo 🦀 fim")
            .unwrap();
        doc.set_comment_ranges(&id, &[StoryRange::new("body", 5, 7)])
            .unwrap();
        let text = || {
            doc.story_segments("body")
                .unwrap()
                .into_iter()
                .filter_map(|segment| match segment.content {
                    SegmentContent::Text(text) => Some(text),
                    _ => None,
                })
                .collect::<String>()
        };
        for _ in 0..3 {
            assert_eq!(text(), "Novo 🦀 fim");
            assert_eq!(doc.story_len("body").unwrap(), 12);
            let anchor = resolved(&doc, &id);
            assert_eq!((anchor.start, anchor.end), (5, 7));
            assert!(undo.undo());
            let anchor = resolved(&doc, &id);
            assert_eq!((anchor.start, anchor.end), (6, 8));
            assert_eq!(text(), "Antes 🦀 depois");
            assert_eq!(doc.story_len("body").unwrap(), 16);
            assert!(undo.redo());
        }
    }

    #[test]
    fn comment_reanchoring_preserves_metadata_and_undo() {
        let doc = EditingDoc::new(800);
        doc.create_story("body", "first second", "Normal", "left")
            .unwrap();
        let id = doc
            .add_comment(
                &[StoryRange::new("body", 0, 5)],
                "Ada",
                DATE,
                Any::from("Review body"),
            )
            .unwrap();
        let metadata = || {
            let txn = doc.doc.transact();
            let comment = txn
                .get_map(COMMENTS)
                .unwrap()
                .get(&txn, &id)
                .unwrap()
                .cast::<MapRef>()
                .unwrap();
            comment
                .iter(&txn)
                .filter(|(key, _)| *key != "anchors")
                .map(|(key, value)| (key.to_owned(), value.to_json(&txn)))
                .collect::<BTreeMap<_, _>>()
        };
        {
            let mut txn = doc.doc.transact_mut_with(doc.client_id);
            let comment = txn
                .get_map(COMMENTS)
                .unwrap()
                .get(&txn, &id)
                .unwrap()
                .cast::<MapRef>()
                .unwrap();
            comment.insert(&mut txn, "parentId", "parent");
            comment.insert(&mut txn, "done", true);
            comment.insert(&mut txn, "custom", "retained");
        }
        let before = metadata();
        let mut undo = doc.undo_manager();
        doc.set_comment_ranges(&id, &[StoryRange::new("body", 6, 12)])
            .unwrap();
        for _ in 0..3 {
            assert_eq!(metadata(), before);
            let anchor = resolved(&doc, &id);
            assert_eq!((anchor.start, anchor.end), (6, 12));
            assert!(undo.undo());
            let anchor = resolved(&doc, &id);
            assert_eq!((anchor.start, anchor.end), (0, 5));
            assert_eq!(metadata(), before);
            assert_eq!(undo.changed_stories(), ["body"]);
            assert!(undo.redo());
        }
    }

    /// Seeds comment 1 over "first" with its reference right after it, a header, and a synced peer.
    fn referenced(doc: &EditingDoc) -> EditingDoc {
        doc.create_story("body", "first second", "Normal", "left")
            .unwrap();
        doc.create_story(HEADER, "Header", "Header", "left")
            .unwrap();
        doc.apply_raw_ops(
            "body",
            vec![
                RawOp::InsertEmbed {
                    index: 5,
                    kind: "field".into(),
                    payload: vec![
                        ("modelKind".into(), Any::from("commentReference")),
                        ("commentId".into(), Any::from(1.0)),
                    ],
                    attrs: Attrs::new(),
                },
                RawOp::SetComment {
                    id: "1".into(),
                    ranges: vec![(0, 5)],
                    author: "Ada".into(),
                    date: DATE.into(),
                    body: Any::Null,
                },
            ],
            &local("Ada"),
        )
        .unwrap();
        let peer = EditingDoc::new(doc.client_id + 1);
        peer.apply_update_v1(&doc.encode_state_as_update_v1())
            .unwrap();
        peer
    }

    fn reference_offsets(doc: &EditingDoc, story: &str) -> Vec<u32> {
        let mut offset = 0;
        let mut found = Vec::new();
        for segment in doc.story_segments(story).unwrap() {
            match segment.content {
                SegmentContent::Text(text) => offset += text.encode_utf16().count() as u32,
                SegmentContent::OtherEmbed { payload, .. } => {
                    if payload.get("modelKind") == Some(&Any::from("commentReference")) {
                        found.push(offset);
                    }
                    offset += 1;
                }
                SegmentContent::Pilcrow(_) => offset += 1,
            }
        }
        found
    }

    #[test]
    fn comment_reanchoring_moves_its_reference_with_undo() {
        let doc = EditingDoc::new(803);
        referenced(&doc);
        let mut undo = doc.undo_manager();
        doc.set_comment_ranges("1", &[StoryRange::new("body", 7, 13)])
            .unwrap();
        for _ in 0..3 {
            assert_eq!(reference_offsets(&doc, "body"), [12]);
            let anchor = resolved(&doc, "1");
            assert_eq!((anchor.start, anchor.end), (6, 12));
            assert!(undo.undo());
            assert_eq!(reference_offsets(&doc, "body"), [5]);
            let anchor = resolved(&doc, "1");
            assert_eq!((anchor.start, anchor.end), (0, 5));
            assert!(undo.redo());
        }
    }

    #[test]
    fn comment_reanchoring_keeps_a_reference_already_after_the_range() {
        let doc = EditingDoc::new(804);
        referenced(&doc);
        doc.set_comment_ranges("1", &[StoryRange::new("body", 1, 5)])
            .unwrap();
        assert_eq!(reference_offsets(&doc, "body"), [5]);
        doc.set_comment_ranges(
            "1",
            &[StoryRange::new("body", 0, 2), StoryRange::new("body", 3, 5)],
        )
        .unwrap();
        assert_eq!(reference_offsets(&doc, "body"), [5]);
    }

    #[test]
    fn comment_reanchoring_converges_with_a_concurrent_edit() {
        let doc = EditingDoc::new(805);
        let peer = referenced(&doc);
        doc.set_comment_ranges("1", &[StoryRange::new("body", 7, 13)])
            .unwrap();
        peer.apply_raw_ops(
            "body",
            vec![RawOp::Insert {
                index: 0,
                text: "xx".into(),
                attrs: Attrs::new(),
            }],
            &local("Ada"),
        )
        .unwrap();
        sync(&doc, &peer);
        for replica in [&doc, &peer] {
            assert_eq!(reference_offsets(replica, "body"), [14]);
            let anchor = resolved(replica, "1");
            assert_eq!((anchor.start, anchor.end), (8, 14));
        }
        assert_eq!(doc.story_segments("body"), peer.story_segments("body"));
    }

    const HEADER: &str = "header:rId7";

    #[test]
    fn comment_reanchoring_into_another_story_leaves_no_reference_behind() {
        let doc = EditingDoc::new(806);
        referenced(&doc);
        let mut undo = doc.undo_manager();
        doc.set_comment_ranges("1", &[StoryRange::new(HEADER, 0, 4)])
            .unwrap();
        for _ in 0..2 {
            assert!(reference_offsets(&doc, "body").is_empty());
            assert_eq!(reference_offsets(&doc, HEADER), [4]);
            assert!(undo.undo());
            assert_eq!(reference_offsets(&doc, "body"), [5]);
            assert!(reference_offsets(&doc, HEADER).is_empty());
            assert!(undo.redo());
        }
    }

    #[test]
    fn raw_comment_replacement_moves_its_reference() {
        let doc = EditingDoc::new(807);
        referenced(&doc);
        let replace = |story: &str, ranges| {
            doc.apply_raw_ops(
                story,
                vec![RawOp::SetComment {
                    id: "1".into(),
                    ranges,
                    author: "Ada".into(),
                    date: DATE.into(),
                    body: Any::Null,
                }],
                &local("Ada"),
            )
            .unwrap();
        };
        replace("body", vec![(7, 13)]);
        assert_eq!(reference_offsets(&doc, "body"), [12]);
        assert_eq!(
            (resolved(&doc, "1").start, resolved(&doc, "1").end),
            (6, 12)
        );
        replace(HEADER, vec![(0, 4)]);
        assert!(reference_offsets(&doc, "body").is_empty());
        assert_eq!(reference_offsets(&doc, HEADER), [4]);
    }

    #[test]
    fn concurrent_comment_reanchors_keep_one_reference_in_either_sync_order() {
        let moves = [
            StoryRange::new("body", 7, 13),
            StoryRange::new(HEADER, 0, 4),
        ];
        for peer_first in [false, true] {
            for (left, right, struck) in [
                (&moves[0], &moves[1], false),
                (&moves[0], &moves[1], true),
                (&moves[0], &moves[0], false),
            ] {
                let doc = EditingDoc::new(808);
                let peer = referenced(&doc);
                doc.set_comment_ranges("1", std::slice::from_ref(left))
                    .unwrap();
                if struck {
                    let at = reference_offsets(&doc, "body")[0];
                    let reference = StoryRange::new("body", at, at + 1);
                    doc.delete_range(&local("Ada").suggesting(), reference)
                        .unwrap();
                }
                peer.set_comment_ranges("1", std::slice::from_ref(right))
                    .unwrap();
                let (first, second) = if peer_first {
                    (&peer, &doc)
                } else {
                    (&doc, &peer)
                };
                first
                    .apply_update_v1(&second.encode_state_as_update_v1())
                    .unwrap();
                second
                    .apply_update_v1(&first.encode_state_as_update_v1())
                    .unwrap();
                sync(&doc, &peer);
                let anchor = resolved(&doc, "1");
                for replica in [&doc, &peer] {
                    let references: Vec<_> = ["body", HEADER]
                        .into_iter()
                        .flat_map(|story| {
                            reference_offsets(replica, story)
                                .into_iter()
                                .map(move |offset| (story.to_owned(), offset))
                        })
                        .collect();
                    assert_eq!(references, [(anchor.story.clone(), anchor.end)]);
                    assert_eq!(resolved(replica, "1"), anchor);
                }
                for story in ["body", HEADER] {
                    assert_eq!(doc.story_segments(story), peer.story_segments(story));
                }
            }
        }
    }

    #[test]
    fn loading_and_metadata_updates_keep_a_lone_reference_away_from_its_range() {
        let doc = EditingDoc::new(809);
        doc.create_story("body", "first second", "Normal", "left")
            .unwrap();
        doc.apply_raw_ops(
            "body",
            vec![
                RawOp::InsertEmbed {
                    index: 12,
                    kind: "field".into(),
                    payload: vec![
                        ("modelKind".into(), Any::from("commentReference")),
                        ("commentId".into(), Any::from(1.0)),
                    ],
                    attrs: Attrs::new(),
                },
                RawOp::SetComment {
                    id: "1".into(),
                    ranges: vec![(0, 5)],
                    author: "Ada".into(),
                    date: DATE.into(),
                    body: Any::Null,
                },
            ],
            &local("Ada"),
        )
        .unwrap();
        let peer = EditingDoc::new(810);
        peer.apply_update_v1(&doc.encode_state_as_update_v1())
            .unwrap();
        assert_eq!(reference_offsets(&peer, "body"), [12]);
        {
            let mut txn = doc.yrs_doc().transact_mut();
            let Some(Out::YMap(comment)) = txn
                .get_map(COMMENTS)
                .and_then(|comments| comments.get(&txn, "1"))
            else {
                panic!("comment");
            };
            comment.insert(&mut txn, "done", true);
        }
        sync(&doc, &peer);
        for replica in [&doc, &peer] {
            assert_eq!(reference_offsets(replica, "body"), [12]);
        }

        doc.apply_raw_ops(
            "body",
            vec![
                RawOp::Delete { index: 12, len: 1 },
                RawOp::InsertEmbed {
                    index: 8,
                    kind: "field".into(),
                    payload: vec![
                        ("modelKind".into(), Any::from("commentReference")),
                        ("commentId".into(), Any::from(1.0)),
                    ],
                    attrs: Attrs::new(),
                },
            ],
            &local("Ada"),
        )
        .unwrap();
        sync(&doc, &peer);
        for replica in [&doc, &peer] {
            assert_eq!(reference_offsets(replica, "body"), [8]);
        }
    }

    #[test]
    fn loading_and_metadata_updates_keep_every_reference_of_a_comment_across_stories() {
        let doc = EditingDoc::new(811);
        doc.create_story("body", "first second", "Normal", "left")
            .unwrap();
        doc.create_story(HEADER, "Header", "Header", "left")
            .unwrap();
        let reference = |index| RawOp::InsertEmbed {
            index,
            kind: "field".into(),
            payload: vec![
                ("modelKind".into(), Any::from("commentReference")),
                ("commentId".into(), Any::from(1.0)),
            ],
            attrs: Attrs::new(),
        };
        doc.apply_raw_ops(
            "body",
            vec![
                reference(12),
                RawOp::SetComment {
                    id: "1".into(),
                    ranges: vec![(0, 5)],
                    author: "Ada".into(),
                    date: DATE.into(),
                    body: Any::Null,
                },
            ],
            &local("Ada"),
        )
        .unwrap();
        doc.apply_raw_ops(HEADER, vec![reference(4)], &local("Ada"))
            .unwrap();
        {
            let mut txn = doc.doc.transact_mut_with(doc.client_id);
            let anchors: Vec<Any> = [("body", 0, 5), (HEADER, 0, 4)]
                .into_iter()
                .map(|(story, start, end)| {
                    let text = story_ref(&txn, story).unwrap();
                    let start = text.sticky_index(&txn, start, Assoc::After).unwrap();
                    let end = text.sticky_index(&txn, end, Assoc::Before).unwrap();
                    anchor_value(story, &start, &end)
                })
                .collect();
            let comment = txn
                .get_map(COMMENTS)
                .and_then(|comments| comments.get(&txn, "1"))
                .and_then(|value| value.cast::<MapRef>().ok())
                .unwrap();
            comment.insert(&mut txn, "anchors", Any::Array(Arc::from(anchors)));
        }
        let placed = |replica: &EditingDoc| {
            (
                reference_offsets(replica, "body"),
                reference_offsets(replica, HEADER),
            )
        };
        assert_eq!(placed(&doc), (vec![12], vec![4]));
        let peer = EditingDoc::new(812);
        peer.apply_update_v1(&doc.encode_state_as_update_v1())
            .unwrap();
        assert_eq!(placed(&peer), (vec![12], vec![4]));
        {
            let mut txn = doc.yrs_doc().transact_mut();
            let Some(Out::YMap(comment)) = txn
                .get_map(COMMENTS)
                .and_then(|comments| comments.get(&txn, "1"))
            else {
                panic!("comment");
            };
            comment.insert(&mut txn, "done", true);
        }
        sync(&doc, &peer);
        for replica in [&doc, &peer] {
            assert_eq!(placed(replica), (vec![12], vec![4]));
        }
    }

    #[test]
    fn a_winning_start_only_reanchor_drops_the_losing_moves_reference() {
        let start_only = StoryRange::new("body", 2, 5);
        let moved = StoryRange::new(HEADER, 0, 4);
        for peer_first in [false, true] {
            for (left, right) in [(&start_only, &moved), (&moved, &start_only)] {
                let doc = EditingDoc::new(808);
                let peer = referenced(&doc);
                doc.set_comment_ranges("1", std::slice::from_ref(left))
                    .unwrap();
                peer.set_comment_ranges("1", std::slice::from_ref(right))
                    .unwrap();
                let (first, second) = if peer_first {
                    (&peer, &doc)
                } else {
                    (&doc, &peer)
                };
                first
                    .apply_update_v1(&second.encode_state_as_update_v1())
                    .unwrap();
                second
                    .apply_update_v1(&first.encode_state_as_update_v1())
                    .unwrap();
                sync(&doc, &peer);
                let anchor = resolved(&doc, "1");
                for replica in [&doc, &peer] {
                    let references: Vec<_> = ["body", HEADER]
                        .into_iter()
                        .flat_map(|story| {
                            reference_offsets(replica, story)
                                .into_iter()
                                .map(move |offset| (story.to_owned(), offset))
                        })
                        .collect();
                    assert!(references.len() <= 1, "{references:?}");
                    assert!(
                        references
                            .iter()
                            .all(|(story, offset)| *story == anchor.story && *offset == anchor.end),
                        "{references:?} vs {anchor:?}"
                    );
                    assert_eq!(resolved(replica, "1"), anchor);
                }
                for story in ["body", HEADER] {
                    assert_eq!(doc.story_segments(story), peer.story_segments(story));
                }
            }
        }
    }

    #[test]
    fn seed_story_returns_ids_in_order_and_marks_paragraphs() {
        let doc = EditingDoc::new(100);
        let ids = doc
            .seed_story(
                "body",
                &[
                    seed_paragraph("one"),
                    seed_paragraph("two"),
                    seed_paragraph(""),
                ],
            )
            .unwrap();
        assert_eq!(ids.len(), 3);
        let segments = doc.story_segments("body").unwrap();
        let joined: String = segments
            .iter()
            .filter_map(|segment| match &segment.content {
                SegmentContent::Text(text) => Some(text.clone()),
                _ => None,
            })
            .collect();
        assert_eq!(joined, "onetwo");
        assert_eq!(doc.story_len("body").unwrap(), 3 + "onetwo".len() as u32);
    }

    #[test]
    fn seed_story_rejects_breaks_without_committing() {
        let doc = EditingDoc::new(100);
        let result = doc.seed_story("body", &[seed_paragraph("ok"), seed_paragraph("bad\ntext")]);
        assert!(matches!(result, Err(OpError::TextContainsBreak)));
        assert!(matches!(
            doc.story_len("body"),
            Err(EditError::StoryNotFound(_))
        ));
    }

    #[test]
    fn seed_story_rejects_empty_and_existing() {
        let doc = EditingDoc::new(100);
        assert!(matches!(
            doc.seed_story("body", &[]),
            Err(OpError::EmptyRange)
        ));
        doc.seed_story("body", &[seed_paragraph("a")]).unwrap();
        assert!(matches!(
            doc.seed_story("body", &[seed_paragraph("b")]),
            Err(OpError::StoryExists(_))
        ));
    }

    #[test]
    fn local_worker_update_remains_owned_by_main_undo() {
        let main = seed("before");
        let worker = EditingDoc::new(200);
        worker
            .apply_update_v1(&main.encode_state_as_update_v1())
            .unwrap();
        let mut undo = main.undo_manager();

        worker
            .insert_text(
                &local("worker"),
                Position::new("body", 6),
                " after",
                FormatPolicy::Plain,
            )
            .unwrap();
        main.apply_local_update_v1(&worker.encode_state_as_update_v1())
            .unwrap();

        assert_eq!(main.paragraphs("body").unwrap()[0].text, "before after");
        assert!(undo.undo());
        assert_eq!(main.paragraphs("body").unwrap()[0].text, "before");
    }

    #[test]
    fn host_worker_update_preserves_earlier_local_undo() {
        let main = seed("before");
        let mut undo = main.undo_manager();
        main.insert_text(
            &local("main"),
            Position::new("body", 6),
            " local",
            FormatPolicy::Plain,
        )
        .unwrap();
        let worker = EditingDoc::new(200);
        worker
            .apply_update_v1(&main.encode_state_as_update_v1())
            .unwrap();
        worker
            .insert_text(
                &local("worker"),
                Position::new("body", 0),
                "host ",
                FormatPolicy::Plain,
            )
            .unwrap();
        main.apply_host_update_v1(&worker.encode_state_as_update_v1())
            .unwrap();

        assert_eq!(
            main.paragraphs("body").unwrap()[0].text,
            "host before local"
        );
        assert!(undo.undo());
        assert_eq!(main.paragraphs("body").unwrap()[0].text, "host before");
        assert!(!undo.undo());
    }

    #[test]
    fn state_vector_diff_converges_and_rejects_invalid_vectors() {
        let left = seed("before");
        let right = EditingDoc::new(200);
        right
            .apply_update_v1(&left.encode_state_as_update_v1())
            .unwrap();
        let baseline = right.encode_state_vector_v1();

        left.insert_text(
            &local("left"),
            Position::new("body", 6),
            " after",
            FormatPolicy::Plain,
        )
        .unwrap();
        let update = left.encode_diff_v1(&baseline).unwrap();
        right.apply_update_v1(&update).unwrap();

        assert_eq!(left.paragraphs("body"), right.paragraphs("body"));
        assert_eq!(
            left.encode_state_vector_v1(),
            right.encode_state_vector_v1()
        );
        assert!(matches!(
            left.encode_diff_v1(&[0xff]),
            Err(EditError::InvalidStateVector(_))
        ));
    }

    #[test]
    fn assoc_orientation_lock() {
        let (a, b) = peers("ab", 1, 2);
        let story = story_ref(&a.doc.transact(), "body").unwrap();
        let after = story
            .sticky_index(&a.doc.transact(), 1, Assoc::After)
            .unwrap();
        let before = story
            .sticky_index(&a.doc.transact(), 1, Assoc::Before)
            .unwrap();
        b.insert_text(
            &local("B"),
            Position::new("body", 1),
            "X",
            FormatPolicy::Plain,
        )
        .unwrap();
        a.apply_update_v1(&b.encode_state_as_update_v1()).unwrap();
        // Actual behavior: After follows the concurrent insertion; Before stays before it.
        let txn = a.doc.transact();
        assert_eq!(
            (
                after.get_offset(&txn).unwrap().index,
                before.get_offset(&txn).unwrap().index
            ),
            (2, 1)
        );
    }

    #[test]
    fn split_merge_are_clean_sequence_ops_under_concurrency() {
        let (a, b) = peers("left suffix", 1, 2);
        let split = a
            .split_paragraph(&local("A"), Position::new("body", 5), None)
            .unwrap();
        b.insert_text(
            &local("B"),
            Position::new("body", 8),
            "REMOTE ",
            FormatPolicy::Plain,
        )
        .unwrap();
        sync(&a, &b);

        let paragraphs = a.paragraphs("body").unwrap();
        assert_eq!(paragraphs[0].text, "left ");
        assert_eq!(paragraphs[1].text, "sufREMOTE fix");
        assert_eq!(paragraphs, b.paragraphs("body").unwrap());
        assert_eq!(a.paragraphs("header:rId7").unwrap()[0].text, "Header");

        // The contract split gives the FIRST half the original paraId; its mark is the new
        // pilcrow at the split point.
        assert_eq!(
            a.paragraph_mark_position(&split.first_para_id).unwrap(),
            Position::new("body", 5)
        );
        a.merge_paragraphs(&local("A"), &split.first_para_id, MergeDirection::Forward)
            .unwrap();
        sync(&a, &b);
        assert_eq!(a.paragraphs("body").unwrap()[0].text, "left sufREMOTE fix");

        let merged_para_id = a.paragraphs("body").unwrap()[0].para_id.clone();
        a.toggle_format(
            &local("A"),
            StoryRange::new("body", 0, 4),
            SimpleFormat::Bold,
        )
        .unwrap();
        a.set_paragraph_attr(&merged_para_id, "alignment", Any::from("right"))
            .unwrap();
        sync(&a, &b);
        assert_eq!(
            marker_attributes(&a, "left").get("bold"),
            Some(&Any::Bool(true))
        );
        assert_eq!(
            a.paragraphs("body").unwrap()[0].properties.get("alignment"),
            Some(&Any::from("right"))
        );
        assert_eq!(a.paragraphs("body").unwrap(), b.paragraphs("body").unwrap());
        assert_eq!(
            a.doc.transact().state_vector(),
            b.doc.transact().state_vector(),
            "replicas contain identical CRDT history"
        );
    }

    #[test]
    fn comment_anchor_survives_insert_split_and_delete_undo_redo() {
        let baseline = seed("alpha beta gamma omega");
        let comment_id = baseline
            .add_comment(
                &[StoryRange::new("body", 6, 16)],
                "Reviewer",
                DATE,
                Any::from("comment body"),
            )
            .unwrap();
        let update = baseline.encode_state_as_update_v1();
        let a = EditingDoc::new(1);
        let b = EditingDoc::new(2);
        a.apply_update_v1(&update).unwrap();
        b.apply_update_v1(&update).unwrap();

        b.insert_text(
            &local("B"),
            Position::new("body", 11),
            "REMOTE ",
            FormatPolicy::Plain,
        )
        .unwrap();
        sync(&a, &b);
        assert_eq!(
            (
                resolved(&a, &comment_id).start,
                resolved(&a, &comment_id).end
            ),
            (6, 23)
        );

        a.split_paragraph(&local("A"), Position::new("body", 11), None)
            .unwrap();
        let before_delete = resolved(&a, &comment_id);
        assert_eq!((before_delete.start, before_delete.end), (6, 24));

        let mut undo = a.undo_manager();
        // Delete strictly inside the annotation, leaving both boundary identities alive. yrs can
        // follow ordinary redone chains, but does not promise the exact original side when the
        // boundary item itself is deleted and recreated (and cannot recover it after GC).
        a.delete_range(&local("A"), StoryRange::new("body", 13, 19))
            .unwrap();
        let after_delete = resolved(&a, &comment_id);
        assert_eq!((after_delete.start, after_delete.end), (6, 18));

        assert!(undo.undo());
        let after_undo = resolved(&a, &comment_id);
        assert_eq!((after_undo.start, after_undo.end), (6, 24));
        assert!(undo.redo());
        let after_redo = resolved(&a, &comment_id);
        assert_eq!((after_redo.start, after_redo.end), (6, 18));
    }

    #[test]
    fn case_e_plain_insert_inherits_delete_but_suggested_insert_is_legal() {
        let (plain_a, plain_b) = peers("abcdef", 1, 2);
        plain_a
            .delete_range(&suggesting("Alice"), StoryRange::new("body", 2, 4))
            .unwrap();
        plain_b
            .insert_text(
                &local("Bob"),
                Position::new("body", 3),
                "PLAIN",
                FormatPolicy::Plain,
            )
            .unwrap();
        sync(&plain_a, &plain_b);
        let wrong = marker_attributes(&plain_a, "PLAIN");
        // Wrong but unavoidable case E: Alice's concurrent range format captures Bob's plain text.
        assert_eq!(revision_author(&wrong, DEL).as_deref(), Some("Alice"));
        assert_eq!(revision_author(&wrong, INS), None);

        let (suggest_a, suggest_b) = peers("abcdef", 11, 12);
        suggest_a
            .delete_range(&suggesting("Alice"), StoryRange::new("body", 2, 4))
            .unwrap();
        suggest_b
            .insert_text(
                &suggesting("Bob"),
                Position::new("body", 3),
                "SUGGEST",
                FormatPolicy::Plain,
            )
            .unwrap();
        sync(&suggest_a, &suggest_b);
        let legal = marker_attributes(&suggest_a, "SUGGEST");
        // Suggesting mode makes the same race legal and reviewable as nested w:ins > w:del.
        assert_eq!(revision_author(&legal, DEL).as_deref(), Some("Alice"));
        assert_eq!(revision_author(&legal, INS).as_deref(), Some("Bob"));
    }

    fn restarted(doc: &EditingDoc, client_id: u64) -> EditingDoc {
        let restarted = EditingDoc::new(client_id);
        restarted
            .apply_update_v1(&doc.encode_state_as_update_v1())
            .unwrap();
        restarted
    }

    #[test]
    fn a_comment_added_after_a_same_client_restart_keeps_the_earlier_comment() {
        let before = restarted(&seed("first second"), 41);
        let first = before
            .add_comment(
                &[StoryRange::new("body", 0, 5)],
                "Ada",
                DATE,
                Any::from("First"),
            )
            .unwrap();
        let after = restarted(&before, 41);
        let second = after
            .add_comment(
                &[StoryRange::new("body", 6, 12)],
                "Ada",
                DATE,
                Any::from("Second"),
            )
            .unwrap();

        assert_ne!(first, second);
        let comments = after.list_comments().unwrap();
        let bodies: BTreeMap<String, Any> = comments
            .iter()
            .map(|comment| (comment.id.clone(), comment.body.clone()))
            .collect();
        assert_eq!(comments.len(), 2);
        assert_eq!(bodies.get(&first), Some(&Any::from("First")));
        assert_eq!(bodies.get(&second), Some(&Any::from("Second")));
    }

    #[test]
    fn suggesting_inserts_after_a_same_client_restart_get_their_own_revision_ids() {
        let before = restarted(&seed("alpha beta gamma delta"), 41);
        let first = before
            .insert_text(
                &suggesting("Ada"),
                Position::new("body", 0),
                "One ",
                FormatPolicy::Plain,
            )
            .unwrap()
            .revision_ids;
        let after = restarted(&before, 41);
        let second = after
            .insert_text(
                &suggesting("Ada"),
                Position::new("body", 20),
                " Two",
                FormatPolicy::Plain,
            )
            .unwrap()
            .revision_ids;

        assert_ne!(first, second);
        let ids: BTreeSet<String> = after
            .list_revisions()
            .unwrap()
            .into_iter()
            .map(|revision| revision.change.revision_id)
            .collect();
        assert_eq!(ids.len(), 2, "{ids:?}");
    }

    #[test]
    fn a_fresh_document_draws_ids_from_zero() {
        let doc = EditingDoc::new(41);
        let para = doc
            .create_story("body", "Alpha link Omega", "Normal", "left")
            .unwrap();
        let split = doc
            .split_paragraph(&suggesting("Bob"), Position::new("body", 10), None)
            .unwrap();
        let insertion = doc
            .insert_text(
                &suggesting("Alice"),
                Position::new("body", 12),
                "NEW",
                FormatPolicy::Inherit,
            )
            .unwrap();
        let comment = doc
            .add_comment(
                &[StoryRange::new("body", 6, 10)],
                "Reviewer",
                DATE,
                Any::from("anchor"),
            )
            .unwrap();

        assert_eq!(para, "41:0");
        assert_eq!(split.first_para_id, "41:0");
        assert_eq!(split.second_para_id, "41:1");
        assert_eq!(split.revision_ids, ["41:2"]);
        assert_eq!(insertion.revision_ids, ["41:3"]);
        assert_eq!(comment, "41:4");
    }
}

pub mod bridge;
