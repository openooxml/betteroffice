//! Paragraph identities: session keys, Word paragraph IDs and anchors.
//!
//! A pilcrow's `paraId` is the opaque session key every op addresses; it is
//! never saved. A paragraph's Word paragraph ID (`w14:paraId`) is its
//! `ooxmlParaId` binding when the session allocated one, else the immutable
//! `sourceParaId` seeding recorded from the source package. Identity moves
//! with the paragraph: a split's first half keeps it and the second half is
//! allocated a fresh one, a plain merge keeps the earlier paragraph's and a
//! tracked join the later one's. A paragraph that closes a section keeps its
//! own, unless one it is joined with closes one too. Editor-only paragraphs carry
//! `paraOrigin: synthetic` until authoring promotes them.
//!
//! Allocated IDs are recorded as claims `{id}/{owner}` in the replicated
//! [`PARAGRAPH_IDS`] map and published once a save wrote them; a claim keeps
//! its ID reserved after the paragraph is deleted. Source paragraphs outside
//! the stories (separators, comments, retained XML) take IDs by occurrence in
//! [`SOURCE_PARAGRAPH_IDS`]. Duplicates are repaired by ownership: source and
//! published claims keep their IDs over unpublished ones and copies, and only
//! an explicit persistence repairs duplicated source IDs.

mod breaks;
mod unit_matches;

use std::cell::{Cell, OnceCell, RefCell};
use std::collections::hash_map::Entry;
use std::collections::{BTreeMap, BTreeSet, HashMap, HashSet};
use std::mem::size_of;
use std::rc::Rc;
use std::sync::atomic::{AtomicBool, Ordering};
use std::sync::{Arc, Mutex, OnceLock};

use base64::Engine as _;
use base64::engine::general_purpose::URL_SAFE_NO_PAD;
use docx_parse::paragraph_identity::{
    ParagraphOccurrence, UnusualSpots, allocate_paragraph_id_where, format_paragraph_id,
    holds_only_text, paragraph_occurrences, parse_paragraph_id,
};
use docx_parse::paragraph_patch::{LegacyParagraphV1, ParagraphPatchV1, PatchErrorCode};
use docx_parse::serializer::{
    ParagraphPatchSource, S13EditedLines, S13PageNumber, S13PageNumbers, S13StayedRun,
    S13StayedUnits, S13TablePatch, S13WrittenParagraph, holds_break, numbers_in_place,
};
use ooxml_opc::PackageBytes;
use yrs::branch::Branch;
use yrs::types::text::YChange;
use yrs::types::{Delta, EntryChange, Event};
use yrs::{
    Any, BranchID, DeepObservable, Doc, Map, MapRef, Observable, Out, ReadTxn, Subscription, Text,
    TextRef, Transact, Transaction, TransactionMut,
};

use crate::bridge::run_size_provenance::ParagraphSizes;
use crate::format::KeptReason;
use crate::page_references::{Shown, holds_unit, renumbered, units_width};
use crate::{
    EditCtx, EditError, EditResult, EditingDoc, KIND_KEY, PARA_ID, ParagraphId, STORIES, StoryId,
    map_string, pilcrows, story_ref,
};

/// Pilcrow key: a Word paragraph ID the session allocated.
pub(crate) const OOXML_PARA_ID: &str = "ooxmlParaId";
/// Pilcrow key: the source paragraph ID seeding recorded.
pub(crate) const SOURCE_PARA_ID: &str = "sourceParaId";
/// Pilcrow key: `synthetic` for a paragraph the editor added.
pub(crate) const PARA_ORIGIN: &str = "paraOrigin";
pub(crate) const SYNTHETIC: &str = "synthetic";
/// Root map of allocation claims.
pub(crate) const PARAGRAPH_IDS: &str = "paragraphIds";
/// Root map of IDs assigned to source paragraphs outside the stories.
pub(crate) const SOURCE_PARAGRAPH_IDS: &str = "sourceParagraphIds";
/// Root map holding the opening generation.
pub(crate) const SESSION: &str = "session";
pub(crate) const GENERATION: &str = "generation";
/// Tells the file a document was filled from, if that holds data of fields; see
/// [`SourceIndex::field_source`].
const FIELD_SOURCE: &str = "fieldSource";

fn fresh_generation(document: &EditingDoc) -> String {
    let [high, low] = draw_entropy(Some(document));
    format!("{high:016x}{low:016x}")
}

pub(crate) fn entropy() -> [u64; 2] {
    draw_entropy(None)
}

#[cfg(all(feature = "wasm", target_arch = "wasm32"))]
fn draw_entropy(_document: Option<&EditingDoc>) -> [u64; 2] {
    platform_random().unwrap_or_else(|| [fallback_draw(), fallback_draw()])
}

#[cfg(all(feature = "wasm", target_arch = "wasm32"))]
pub(crate) fn fallback_draw() -> u64 {
    combine_draws(js_sys::Math::random(), js_sys::Math::random())
}

/// One 64-bit word from two draws in `[0, 1)`: 32 high bits from `high`, 32 low bits from `low`.
#[cfg_attr(not(all(feature = "wasm", target_arch = "wasm32")), allow(dead_code))]
pub(crate) fn combine_draws(high: f64, low: f64) -> u64 {
    let half = |draw: f64| (draw * 4_294_967_296.0).clamp(0.0, 4_294_967_295.0) as u64;
    half(high) << 32 | half(low)
}

/// Full 64-bit words from `globalThis.crypto.getRandomValues`, or `None` when the host lacks it
/// or its lookup or call fails.
#[cfg(all(feature = "wasm", target_arch = "wasm32"))]
pub(crate) fn platform_random<const N: usize>() -> Option<[u64; N]> {
    use wasm_bindgen::JsCast;
    let crypto = js_sys::Reflect::get(&js_sys::global(), &"crypto".into()).ok()?;
    let fill = js_sys::Reflect::get(&crypto, &"getRandomValues".into())
        .ok()?
        .dyn_into::<js_sys::Function>()
        .ok()?;
    let buffer = js_sys::Uint8Array::new_with_length((N * 8) as u32);
    let target: &wasm_bindgen::JsValue = buffer.as_ref();
    fill.call1(&crypto, target).ok()?;
    let bytes = buffer.to_vec();
    Some(std::array::from_fn(|index| {
        let mut word = [0u8; 8];
        word.copy_from_slice(&bytes[index * 8..index * 8 + 8]);
        u64::from_le_bytes(word)
    }))
}

#[cfg(all(
    target_family = "wasm",
    target_os = "unknown",
    not(all(feature = "wasm", target_arch = "wasm32"))
))]
fn draw_entropy(document: Option<&EditingDoc>) -> [u64; 2] {
    static DRAWS: std::sync::atomic::AtomicU64 = std::sync::atomic::AtomicU64::new(0);
    let counter = DRAWS.fetch_add(1, Ordering::Relaxed);
    bare_wasm_entropy(counter, document)
}

#[cfg(any(
    test,
    all(
        target_family = "wasm",
        target_os = "unknown",
        not(all(feature = "wasm", target_arch = "wasm32"))
    )
))]
fn bare_wasm_entropy(counter: u64, document: Option<&EditingDoc>) -> [u64; 2] {
    use crate::batch::splitmix64;
    let draw = splitmix64(counter);
    let bytes_hash = document.map_or(0, EditingDoc::opening_package_hash);
    [splitmix64(draw), splitmix64(draw ^ 1 ^ bytes_hash)]
}

#[cfg(any(
    test,
    all(
        target_family = "wasm",
        target_os = "unknown",
        not(all(feature = "wasm", target_arch = "wasm32"))
    )
))]
fn digest_prefix(digest: &str) -> u64 {
    u64::from_str_radix(&digest[..16], 16).expect("package digest is SHA-256")
}

#[cfg(not(any(
    all(feature = "wasm", target_arch = "wasm32"),
    all(target_family = "wasm", target_os = "unknown")
)))]
fn draw_entropy(_document: Option<&EditingDoc>) -> [u64; 2] {
    use std::hash::{BuildHasher, Hasher};
    static OPENINGS: std::sync::atomic::AtomicU64 = std::sync::atomic::AtomicU64::new(0);
    let opening = OPENINGS.fetch_add(1, Ordering::Relaxed);
    let nanos = std::time::SystemTime::now()
        .duration_since(std::time::UNIX_EPOCH)
        .map_or(0, |elapsed| elapsed.as_nanos());
    [0u64, 1].map(|lane| {
        let mut hasher = std::collections::hash_map::RandomState::new().build_hasher();
        hasher.write_u64(lane);
        hasher.write_u128(nanos);
        hasher.write_u64(opening);
        hasher.finish()
    })
}

/// Kind of Word story a source part holds.
#[derive(Clone, Copy, Debug, Eq, Hash, PartialEq, serde::Serialize, serde::Deserialize)]
#[serde(deny_unknown_fields)]
pub enum SourceStoryKind {
    Body,
    Header,
    Footer,
    Footnote,
    Endnote,
    Comment,
}

/// A Word story qualified by the package part it is read from.
#[derive(Clone, Debug, Eq, Hash, PartialEq, serde::Serialize, serde::Deserialize)]
#[serde(deny_unknown_fields)]
pub struct SourceStory {
    /// The OPC part name, such as `/word/document.xml`.
    pub part_uri: String,
    pub kind: SourceStoryKind,
    /// The note or comment ID, for the stories that share a part.
    #[serde(deserialize_with = "crate::peer_bootstrap::required_option")]
    pub item_id: Option<String>,
}

/// A paragraph occurrence in the exact source package.
#[derive(Clone, Debug, Eq, Hash, PartialEq)]
pub struct SourceParagraphRef {
    pub package_sha256: String,
    pub part_uri: String,
    /// Zero-based among the part's `w:p` elements in document order.
    pub paragraph_ordinal: u32,
}

/// Where a paragraph came from.
#[derive(Clone, Copy, Debug, Eq, PartialEq)]
pub enum ParagraphOrigin {
    Source,
    Authored,
    /// Added by the editor; it saves without an ID until content is authored into it.
    Synthetic,
}

/// Where a paragraph's Word paragraph ID comes from.
#[derive(Clone, Copy, Debug, Eq, PartialEq)]
pub enum ParagraphIdOrigin {
    /// Present in the source package.
    Source,
    /// Allocated when the paragraph was authored.
    Authored,
    /// Allocated by [`EditingDoc::persist_paragraph_ids`].
    Persisted,
    /// Allocated to replace a duplicate.
    Repaired,
}

impl ParagraphIdOrigin {
    /// The lowercase wire name.
    pub fn as_str(self) -> &'static str {
        match self {
            Self::Source => "source",
            Self::Authored => "authored",
            Self::Persisted => "persisted",
            Self::Repaired => "repaired",
        }
    }

    fn parse(value: &str) -> Self {
        match value {
            "persisted" => Self::Persisted,
            "repaired" => Self::Repaired,
            _ => Self::Authored,
        }
    }
}

/// Addresses one paragraph.
#[derive(Clone, Debug, Eq, PartialEq)]
pub enum ParagraphAnchor {
    /// A session key in one story of one collaborative document session.
    Session {
        session_id: String,
        story: StoryId,
        para_id: ParagraphId,
    },
    /// A paragraph occurrence in the exact source package.
    Source(SourceParagraphRef),
    /// A saved Word paragraph ID within its source story.
    Persisted { story: SourceStory, para_id: String },
}

/// The paragraph an anchor, assignment or diagnostic names.
#[derive(Clone, Debug, Eq, Hash, PartialEq)]
pub enum ParagraphRef {
    Session {
        story: StoryId,
        para_id: ParagraphId,
    },
    /// A source paragraph outside the session stories.
    Source(SourceParagraphRef),
}

/// One paragraph's identities.
#[derive(Clone, Debug, Eq, PartialEq)]
pub struct ParagraphIdentity {
    pub paragraph: ParagraphRef,
    pub origin: ParagraphOrigin,
    /// The Word paragraph ID the paragraph saves with.
    pub ooxml_para_id: Option<String>,
    pub id_origin: Option<ParagraphIdOrigin>,
    /// The story its persisted anchor is qualified by.
    pub source_story: Option<SourceStory>,
    /// Its occurrence in the retained source package.
    pub source: Option<SourceParagraphRef>,
}

/// Every paragraph's identities: session paragraphs with stories sorted and in
/// document order, then source paragraphs outside the stories in package order.
#[derive(Clone, Debug, Eq, PartialEq)]
pub struct ParagraphIdentities {
    pub session_id: String,
    pub package_sha256: Option<String>,
    pub paragraphs: Vec<ParagraphIdentity>,
}

/// Why an anchor cannot be resolved here.
#[derive(Clone, Copy, Debug, Eq, PartialEq)]
#[non_exhaustive]
pub enum AnchorUnsupported {
    ForeignSession,
    ForeignPackage,
    NoSourcePackage,
}

/// Result of [`EditingDoc::resolve_paragraph_anchor`].
#[derive(Clone, Debug, Eq, PartialEq)]
#[non_exhaustive]
pub enum AnchorResolution {
    Found(ParagraphRef),
    Missing,
    Ambiguous(Vec<ParagraphRef>),
    Unsupported(AnchorUnsupported),
}

/// A paragraph [`EditingDoc::persist_paragraph_ids`] gave a Word paragraph ID.
#[derive(Clone, Debug, Eq, PartialEq)]
pub struct ParagraphIdAssignment {
    pub paragraph: ParagraphRef,
    /// The duplicated session key the paragraph carried before repair.
    pub replaced_para_id: Option<ParagraphId>,
    /// The duplicated Word paragraph ID it replaces.
    pub previous_ooxml_para_id: Option<String>,
    pub ooxml_para_id: String,
    pub origin: ParagraphIdOrigin,
    /// The story its persisted anchor is qualified by.
    pub source_story: Option<SourceStory>,
}

/// A condition persistence reports without failing.
#[derive(Clone, Debug, Eq, PartialEq)]
#[non_exhaustive]
pub enum ParagraphIdDiagnostic {
    /// Saved claims to one ID conflict; the paragraphs keep it and resolve as ambiguous.
    ConflictingSavedIds {
        ooxml_para_id: String,
        paragraphs: Vec<ParagraphRef>,
    },
    /// No retained source package, so source paragraphs outside the stories were not covered.
    NoSourcePackage,
}

/// What [`EditingDoc::persist_paragraph_ids`] applied.
#[derive(Clone, Debug, Default, Eq, PartialEq)]
pub struct PersistedParagraphIds {
    pub assignments: Vec<ParagraphIdAssignment>,
    pub diagnostics: Vec<ParagraphIdDiagnostic>,
}

/// Why [`EditingDoc::persist_paragraph_ids`] changed nothing.
#[derive(Clone, Debug, Eq, PartialEq)]
#[non_exhaustive]
pub enum ParagraphIdRefusal {
    /// A duplicated comment paragraph ID needs repair, but the comment
    /// companion parts reference it, so which comment they mean is ambiguous.
    AmbiguousCommentReference {
        ooxml_para_id: String,
        comment_ids: Vec<String>,
    },
}

/// Paragraph IDs a save applies: IDs for source paragraphs outside the
/// stories, by part and occurrence, and the story parts unchanged since
/// seeding, which it writes as their source bytes with IDs patched in.
/// Story parts that still hold the paragraphs they were seeded with, in
/// order, are spliced: written as their source bytes with only the
/// paragraphs that changed re-serialized.
#[derive(Clone, Debug, Default, Eq, PartialEq)]
pub struct ParagraphSavePlan {
    /// `(part path, ordinal, ID)`.
    pub assignments: Vec<(String, u32, String)>,
    /// `(part path, [(ordinal, ID)])`.
    pub patched_parts: Vec<(String, Vec<(u32, String)>)>,
    pub spliced_parts: Vec<SplicedPart>,
    pub section_spliced_parts: Vec<SplicedPart>,
    /// Parts no paragraph of which can be spliced, because the parser does not read them as
    /// written, whose changes are all run formatting: each is written from the model, or kept as
    /// its source when that would drop structure.
    pub whole_parts: Vec<SplicedPart>,
    /// `(part path, ordinals)`: the paragraphs an edit changed or removed in a part with no splice
    /// plan, which a whole write of it may rightly change. Parts are sorted by path in byte order
    /// (`header10` before `header2`) and each part's ordinals ascend, so the list is the same in
    /// every session.
    pub touched_parts: Vec<(String, Vec<u32>)>,
    /// `(part path, [(ordinal, ID)])`: the paragraphs with a tracked change nobody edited, not even
    /// their formatting, in those parts and in the ones nobody edited at all. One that is written
    /// without an ID goes by `#` and its session key.
    #[doc(hidden)]
    pub unedited_parts: Vec<(String, Vec<(u32, String)>)>,
    /// What the document says of the units of the edited paragraphs in those parts.
    #[doc(hidden)]
    pub edited_parts: Vec<(String, S13EditedLines)>,
    /// Which fields of the opened file the fields of each line are, by the keys of the lines, in the
    /// parts that hold field data.
    #[doc(hidden)]
    pub field_origins: Vec<(String, docx_parse::serializer::FieldOrigins)>,
    /// Each page and column break of the body and of the edited content controls in it, by the key of
    /// the line it stands in, how many units of it before and from and to which other places it could
    /// stand as well. No key for one that is no longer there; an `opens` one is a setting of its line.
    /// The document and its source say so, whoever saves. `None`: there is none to tell of. Empty: the
    /// body has or had breaks, and the document cannot say which is which, as it was filled from
    /// another version of the source.
    #[doc(hidden)]
    pub break_places: Option<Vec<(&'static str, String, [u32; 3])>>,
}

/// A story part whose stories hold the paragraphs seeded from it that they still hold in the
/// same order, with paragraphs the source lacks only next to one seeded from it.
#[derive(Clone, Debug, Default, PartialEq)]
pub struct SplicedPart {
    pub part: String,
    /// Lowercase hex SHA-256 of the source part.
    pub sha256: String,
    /// `(ordinal, session key)` of every paragraph seeded from the part that the stories hold.
    pub paragraphs: Vec<(u32, String)>,
    /// The ordinals of those whose segments changed since seeding.
    pub changed: Vec<u32>,
    pub section_only: Vec<u32>,
    /// Where each paragraph the source lacks goes, in document order.
    pub inserted: Vec<SpliceAnchor>,
    /// The ordinals of the paragraphs seeded from the part that the stories no longer hold.
    pub removed: Vec<u32>,
    /// `(removed source ordinal, first new session key)` for a cell with one source paragraph.
    pub replaced: Vec<(u32, String)>,
    pub paragraph_patches: Vec<ParagraphPatchV1>,
    pub legacy_paragraphs: Vec<LegacyParagraphV1>,
    pub table_patches: Vec<S13TablePatch>,
    /// The ordinals among `changed` whose text, embeds and paragraph properties are as seeded,
    /// only their run formatting changed.
    pub format_only: Vec<u32>,
    /// See [`S13SplicedPart::stayed`](docx_parse::serializer::S13SplicedPart::stayed).
    #[doc(hidden)]
    pub stayed: Vec<S13StayedUnits>,
    /// See [`S13SplicedPart::breaks`](docx_parse::serializer::S13SplicedPart::breaks).
    #[doc(hidden)]
    pub breaks: Option<docx_parse::serializer::S13ToldBreaks>,
}

impl Eq for SplicedPart {}

impl SplicedPart {
    /// Whether anything of the part is written anew. A part that nobody edited has an entry too.
    pub(crate) fn writes(&self) -> bool {
        !(self.changed.is_empty()
            && self.inserted.is_empty()
            && self.removed.is_empty()
            && self.paragraph_patches.is_empty()
            && self.legacy_paragraphs.is_empty()
            && self.table_patches.is_empty())
    }
}

/// Where a spliced part takes a paragraph its source lacks: next to a source paragraph of the
/// same story, with no table or block content control between them.
#[derive(Clone, Copy, Debug, Eq, PartialEq)]
pub enum SpliceAnchor {
    /// Right before the source paragraph with this ordinal.
    Before(u32),
    /// Right after the source paragraph with this ordinal.
    After(u32),
}

impl SpliceAnchor {
    /// Orders anchors as the positions they name.
    pub fn position(self) -> (u32, bool) {
        match self {
            Self::Before(ordinal) => (ordinal, false),
            Self::After(ordinal) => (ordinal, true),
        }
    }
}

/// One paragraph as the seeder lowers it, in document order.
pub(crate) struct SeededParagraph {
    pub(crate) root: String,
    pub(crate) key: String,
    pub(crate) source_para_id: Option<String>,
    /// The paragraph's `w:p` occurrence in its part.
    pub(crate) ordinal: Option<u32>,
    /// `false` for the paragraphs seeding adds.
    pub(crate) source: bool,
}

/// One story part: its path, kind, XML and the root stories seeded from it.
pub(crate) struct SourcePartInput {
    pub(crate) path: String,
    pub(crate) kind: SourceStoryKind,
    pub(crate) xml: String,
    /// `(root story, note ID)`.
    pub(crate) roots: Vec<(String, Option<String>)>,
}

const FIELD_DATA: &str = "fldData";

#[derive(serde::Serialize, serde::Deserialize)]
#[serde(deny_unknown_fields)]
struct SourcePart {
    uri: String,
    /// Lowercase hex SHA-256 of the part's XML.
    sha256: String,
    /// Whether the parser reads the part's XML as written but for `spots`, so its bytes can be kept.
    as_written: bool,
    #[serde(skip)]
    spots: OnceLock<Option<UnusualSpots>>,
    kind: SourceStoryKind,
    #[serde(with = "crate::peer_bootstrap::occurrences")]
    occurrences: Vec<ParagraphOccurrence>,
    #[serde(skip)]
    body_tables: Vec<std::ops::Range<u32>>,
    #[serde(skip)]
    table_checks: (Vec<u32>, bool),
    /// Occurrence ordinal to the session keys seeded from it: one per root
    /// story sharing the part, each a view of the same paragraph, first seeded first.
    #[serde(with = "crate::peer_bootstrap::sorted_map")]
    backed: HashMap<u32, Vec<String>>,
    roots: Vec<String>,
    #[serde(skip)]
    simple_tables: OnceLock<BTreeSet<u32>>,
    #[serde(skip)]
    holds_change: OnceLock<bool>,
    #[serde(skip)]
    unwritten: OnceLock<Vec<u32>>,
    #[serde(skip)]
    field_data: OnceLock<bool>,
    #[serde(skip)]
    holds_permission: OnceLock<bool>,
}

fn holds_permission(xml: &str) -> bool {
    xml.contains("<w:permStart") || xml.contains("<w:permEnd")
}

impl SourcePart {
    /// Whether the part holds a tracked change or something else a save may have to put back; `xml`
    /// reads the part where that is not known.
    fn holds_change<'x>(&self, xml: impl FnOnce() -> Option<&'x str>) -> bool {
        let holds = || xml().is_none_or(docx_parse::serializer::may_hold_unwritten);
        *self.holds_change.get_or_init(holds)
    }

    /// The ordinals of the paragraphs that hold something a save may have to put back; `source` reads
    /// the part where they are not known. `None` while nobody has it.
    fn unwritten<'x>(
        &self,
        source: impl FnOnce() -> Option<&'x ParagraphPatchSource>,
    ) -> Option<&[u32]> {
        if let Some(known) = self.unwritten.get() {
            return Some(known);
        }
        let source = source()?;
        let held = self.occurrences.iter().filter(|occurrence| {
            let xml = source.paragraph_xml(occurrence.tag.start);
            xml.is_some_and(docx_parse::serializer::holds_unwritten)
        });
        let held = held.map(|occurrence| occurrence.ordinal).collect();
        Some(self.unwritten.get_or_init(|| held))
    }

    /// Whether the part holds a passage only some may edit; `xml` as in [`Self::holds_change`].
    fn holds_permission<'x>(&self, xml: impl FnOnce() -> Option<&'x str>) -> bool {
        let holds = || xml().is_some_and(holds_permission);
        *self.holds_permission.get_or_init(holds)
    }

    /// Whether the story `root` was read from the part.
    fn holds_root(&self, root: &str) -> bool {
        let prefix = match self.kind {
            SourceStoryKind::Footnote => Some("fn:"),
            SourceStoryKind::Endnote => Some("en:"),
            _ => None,
        };
        self.roots.iter().any(|own| own == root)
            || prefix.is_some_and(|prefix| root.starts_with(prefix))
    }

    fn story(&self, item_id: Option<&str>) -> SourceStory {
        let itemized = matches!(
            self.kind,
            SourceStoryKind::Footnote | SourceStoryKind::Endnote | SourceStoryKind::Comment
        );
        SourceStory {
            part_uri: self.uri.clone(),
            kind: self.kind,
            item_id: item_id.filter(|_| itemized).map(str::to_owned),
        }
    }

    fn path(&self) -> &str {
        &self.uri[1..]
    }

    fn occurrence(&self, ordinal: u32) -> Option<&ParagraphOccurrence> {
        self.occurrences.get(ordinal as usize)
    }
}

#[derive(serde::Serialize, serde::Deserialize)]
#[serde(deny_unknown_fields)]
struct Seeded {
    root: String,
    #[serde(deserialize_with = "crate::peer_bootstrap::required_option")]
    part: Option<usize>,
    #[serde(deserialize_with = "crate::peer_bootstrap::required_option")]
    ordinal: Option<u32>,
    #[serde(deserialize_with = "crate::peer_bootstrap::required_option")]
    source_para_id: Option<String>,
}

/// Identity index of the retained source package, reconstructible from its bytes.
#[derive(serde::Serialize, serde::Deserialize)]
#[serde(deny_unknown_fields)]
pub(crate) struct SourceIndex {
    package_sha256: String,
    #[serde(skip, default = "empty_package_bytes")]
    bytes: PackageBytes,
    #[serde(skip)]
    pub(crate) parse_limits: docx_parse::ParseLimits,
    /// How the document was opened; see [`docx_parse::xml::read_fields_in_changes`].
    #[serde(skip)]
    fields_in_changes: bool,
    occupied: BTreeSet<u32>,
    /// Story parts in package order.
    parts: Vec<SourcePart>,
    #[serde(with = "crate::peer_bootstrap::sorted_map")]
    roots: HashMap<String, SourceStory>,
    #[serde(with = "crate::peer_bootstrap::sorted_map")]
    seeded: HashMap<String, Seeded>,
    /// IDs the comment companion parts reference.
    comment_references: BTreeSet<u32>,
    #[serde(skip)]
    seed_states: OnceLock<SeedStates>,
    /// The seeded raw marks, where `seed_states` came from a primed session without them.
    #[serde(skip)]
    seed_raw_marks: OnceLock<Option<SeedRawMarks>>,
    #[cfg(test)]
    #[serde(skip)]
    reseed_calls: std::sync::atomic::AtomicUsize,
    #[serde(skip)]
    own_digest: OnceLock<bool>,
    #[serde(skip)]
    group_pictures: OnceLock<crate::bridge::GroupPictureSources>,
    #[serde(skip)]
    render_theme: OnceLock<docx_parse::Theme>,
    #[serde(skip)]
    mirror_margins: OnceLock<bool>,
    #[serde(skip)]
    mark_changes: OnceLock<MarkChanges>,
    /// `(root story, part)` of every header and footer a Strict package names.
    #[serde(skip)]
    headers: OnceLock<Vec<(String, String)>>,
    #[serde(skip)]
    editor_marks: OnceLock<bool>,
    #[serde(skip)]
    run_size_sources: Mutex<BTreeMap<String, Option<Arc<ParagraphSizes>>>>,
    #[serde(skip)]
    run_size_paragraphs: Mutex<BTreeMap<usize, BTreeMap<u32, docx_parse::xml::XmlElement>>>,
    #[serde(skip)]
    run_size_seeded: OnceLock<SeededUnitDigests>,
    /// Seeded digests of paragraphs read from the session while it was unchanged since seeding,
    /// keyed like [`Self::run_size_seeded`].
    #[serde(skip)]
    run_size_unchanged: Mutex<BTreeMap<String, (String, [u8; 32])>>,
}

type MarkChanges = HashMap<(usize, u32), docx_parse::serializer::MarkChange>;

type SeededUnitDigests = BTreeMap<String, Option<(String, [u8; 32])>>;

#[derive(Default)]
struct SeedStates {
    stories: HashMap<String, Arc<StoryState>>,
    patch_table_styles: crate::seed::PatchTableStyles,
    raw_marks: Option<SeedRawMarks>,
    fills: Option<Fills>,
}

/// What a session wrote into the stories of a document when it opened the file.
pub(crate) struct Fills {
    /// The clock of the first unit of each story, and how many there are.
    ranges: BTreeMap<String, (u32, u32)>,
    /// Digest of `ranges`, and of where the lines of each story end.
    digest: [u8; 32],
}

impl Fills {
    /// `txn` reads the document right after its stories were filled.
    fn read<T: ReadTxn>(txn: &T, ranges: BTreeMap<String, (u32, u32)>) -> Self {
        use sha2::{Digest, Sha256};
        let mut digest = Sha256::new();
        for (name, (clock, len)) in &ranges {
            let story = crate::story_text(txn, name);
            let lines = story.map_or_else(Vec::new, |story| crate::op::para_bounds(&story, txn));
            digest.update((name.len() as u64).to_le_bytes());
            digest.update(name);
            let ends = lines.iter().map(|line| line.pilcrow);
            for number in [*clock, *len, lines.len() as u32].into_iter().chain(ends) {
                digest.update(number.to_le_bytes());
            }
        }
        Self {
            ranges,
            digest: digest.finalize().into(),
        }
    }
}

type SeedRawMarks = Vec<(usize, crate::ResolvedRawMark)>;

fn empty_package_bytes() -> PackageBytes {
    Vec::new().into()
}

impl SourceIndex {
    pub(crate) fn keep_body_tables(&mut self, doc: &EditingDoc) {
        if let Some(SourcePackage::Ready(local)) = doc.source.lock().unwrap().as_ref()
            && let Some(own) = local.parts.iter().find(|p| !p.body_tables.is_empty())
            && local.bytes.as_ref() == self.bytes.as_ref()
            && let Some(part) = self.parts.iter_mut().find(|p| p.uri == own.uri)
            && part.kind == own.kind
            && part.as_written
            && part.sha256 == own.sha256
            && part.occurrences == own.occurrences
        {
            part.body_tables.clone_from(&own.body_tables);
            part.table_checks.clone_from(&own.table_checks);
            part.spots.clone_from(&own.spots);
        }
    }

    /// Takes over which parts hold a tracked change from the file `doc` opened, where it is the
    /// same.
    pub(crate) fn keep_holds_change(&mut self, doc: &EditingDoc) {
        if let Some(SourcePackage::Ready(local)) = doc.source.lock().unwrap().as_ref() {
            for part in &mut self.parts {
                let same = |own: &&SourcePart| own.uri == part.uri && own.sha256 == part.sha256;
                if let Some(own) = local.parts.iter().find(same) {
                    part.holds_change = own.holds_change.clone();
                    part.unwritten = own.unwritten.clone();
                    part.holds_permission = own.holds_permission.clone();
                }
            }
        }
    }

    pub(crate) fn attach_peer_source(&mut self, bytes: PackageBytes) -> Result<(), String> {
        for (part_index, part) in self.parts.iter().enumerate() {
            if !part.uri.starts_with('/') || part.uri.len() == 1 {
                return Err("invalid source part URI".to_owned());
            }
            for (ordinal, occurrence) in part.occurrences.iter().enumerate() {
                if occurrence.ordinal as usize != ordinal
                    || occurrence.tag.start >= occurrence.tag.end
                {
                    return Err("invalid source paragraph occurrence".to_owned());
                }
            }
            for (ordinal, views) in &part.backed {
                if *ordinal as usize >= part.occurrences.len() || views.is_empty() {
                    return Err("invalid source paragraph views".to_owned());
                }
                let mut roots = HashSet::new();
                for key in views {
                    let seed = self
                        .seeded
                        .get(key)
                        .ok_or("invalid source paragraph view")?;
                    if seed.part != Some(part_index)
                        || seed.ordinal != Some(*ordinal)
                        || !roots.insert(&seed.root)
                    {
                        return Err("inconsistent source paragraph view".to_owned());
                    }
                }
            }
        }
        for (key, seed) in &self.seeded {
            if let Some(part) = seed.part {
                let part = self.parts.get(part).ok_or("invalid seeded part")?;
                if seed
                    .ordinal
                    .is_some_and(|ordinal| ordinal as usize >= part.occurrences.len())
                {
                    return Err("invalid seeded paragraph ordinal".to_owned());
                }
                if let Some(ordinal) = seed.ordinal
                    && !part
                        .backed
                        .get(&ordinal)
                        .is_some_and(|views| views.contains(key))
                {
                    return Err("seeded paragraph missing its source view".to_owned());
                }
            } else if seed.ordinal.is_some() {
                return Err("seeded paragraph ordinal without a part".to_owned());
            }
        }
        self.bytes = bytes;
        self.render_theme = OnceLock::new();
        self.mirror_margins = OnceLock::new();
        self.mark_changes = OnceLock::new();
        self.headers = OnceLock::new();
        self.editor_marks = OnceLock::new();
        Ok(())
    }

    pub(crate) fn package_digest(&self) -> &str {
        &self.package_sha256
    }

    pub(crate) fn seed_states_initialized(&self) -> bool {
        self.seed_states.get().is_some()
    }

    pub(crate) fn group_picture_sources(&self) -> crate::bridge::GroupPictureSources {
        self.group_pictures
            .get_or_init(|| crate::bridge::group_pictures::source_shapes(self.bytes(), &self.roots))
            .clone()
    }

    pub(crate) fn render_theme(&self) -> &docx_parse::Theme {
        self.render_theme.get_or_init(|| {
            ooxml_opc::RetainedPackage::from_bytes(self.bytes())
                .ok()
                .as_ref()
                .and_then(crate::bridge::package_font_theme)
                .unwrap_or_default()
        })
    }

    /// The internal relationships of the main document part of a Strict file and the parts they
    /// name. Every version reads those of other files.
    fn strict_relationships(&self) -> Vec<(docx_parse::relationships::Relationship, String)> {
        use docx_parse::relationships::{
            RelationshipTarget, parse_relationships, resolve_relationship_target,
        };

        let limits = docx_parse::ParseLimits::default();
        let main = self.body_part_path().unwrap_or("word/document.xml");
        let rels = main.rsplit_once('/').map_or_else(
            || format!("_rels/{main}.rels"),
            |(directory, name)| format!("{directory}/_rels/{name}.rels"),
        );
        let mut budget = docx_parse::ParseBudget::new(&limits);
        self.read_part(&rels)
            .filter(|bytes| {
                String::from_utf8_lossy(bytes)
                    .contains("http://purl.oclc.org/ooxml/officeDocument/relationships/")
            })
            .and_then(|bytes| parse_relationships(&bytes, &rels, &mut budget).ok())
            .into_iter()
            .flat_map(|relationships| relationships.into_values())
            .filter_map(|relationship| {
                match resolve_relationship_target(&rels, &relationship).ok()? {
                    RelationshipTarget::Internal(path) => Some((relationship, path)),
                    RelationshipTarget::External(_) => None,
                }
            })
            .collect()
    }

    fn read_part(&self, path: &str) -> Option<Vec<u8>> {
        let limits = docx_parse::ParseLimits::default();
        let package = ooxml_opc::RetainedPackage::from_bytes(self.bytes()).ok()?;
        let position = package.parts().position(|(name, size)| {
            name.eq_ignore_ascii_case(path) && size <= limits.max_xml_bytes as u64
        })?;
        package.read(position).ok()
    }

    fn headers(&self) -> &[(String, String)] {
        use docx_parse::relationships::relationship_types::{FOOTER, HEADER};

        self.headers.get_or_init(|| {
            self.strict_relationships()
                .into_iter()
                .filter(|(relationship, _)| {
                    matches!(relationship.relationship_type.as_str(), HEADER | FOOTER)
                })
                .map(|(relationship, path)| (format!("hf:{}", relationship.id), path))
                .collect()
        })
    }

    pub(crate) fn mirror_margins(&self) -> bool {
        *self.mirror_margins.get_or_init(|| {
            use docx_parse::relationships::relationship_types::SETTINGS;
            use docx_parse::relationships::{
                RelationshipTarget, parse_relationships, resolve_relationship_target,
            };

            let limits = docx_parse::ParseLimits::default();
            let Ok(package) = ooxml_opc::RetainedPackage::from_bytes(self.bytes()) else {
                return false;
            };
            let read = |path: &str| {
                let position = package.parts().position(|(name, size)| {
                    name.eq_ignore_ascii_case(path) && size <= limits.max_xml_bytes as u64
                })?;
                package.read(position).ok()
            };
            let main = self.roots.get("body").map_or("word/document.xml", |body| {
                body.part_uri.trim_start_matches('/')
            });
            let rels = main.rsplit_once('/').map_or_else(
                || format!("_rels/{main}.rels"),
                |(directory, name)| format!("{directory}/_rels/{name}.rels"),
            );
            let mut budget = docx_parse::ParseBudget::new(&limits);
            let target = read(&rels)
                .and_then(|bytes| parse_relationships(&bytes, &rels, &mut budget).ok())
                .and_then(|relationships| {
                    relationships.values().find_map(|relationship| {
                        if !matches!(
                            relationship.relationship_type.as_str(),
                            SETTINGS
                                | "http://purl.oclc.org/ooxml/officeDocument/relationships/settings"
                        ) {
                            return None;
                        }
                        match resolve_relationship_target(&rels, relationship).ok()? {
                            RelationshipTarget::Internal(path) => Some(path),
                            RelationshipTarget::External(_) => None,
                        }
                    })
                });
            target
                .as_deref()
                .and_then(|path| read(path).map(|bytes| (path, bytes)))
                .or_else(|| read("word/settings.xml").map(|bytes| ("word/settings.xml", bytes)))
                .is_some_and(|(path, bytes)| {
                    docx_parse::xml::parse_xml(&bytes, path, &mut budget).is_ok_and(|settings| {
                        settings
                            .root()
                            .and_then(|root| root.child("w", "mirrorMargins"))
                            .is_some_and(|element| element.parse_boolean("w"))
                    })
                })
        })
    }

    pub(crate) fn bytes(&self) -> PackageBytes {
        self.bytes.clone()
    }

    pub(crate) fn story_part_paths(&self) -> impl Iterator<Item = &str> {
        self.parts.iter().map(SourcePart::path)
    }

    pub(crate) fn body_part_path(&self) -> Option<&str> {
        self.roots
            .get("body")
            .map(|story| story.part_uri.trim_start_matches('/'))
    }

    fn body_part(&self) -> Option<&SourcePart> {
        let path = self.body_part_path()?;
        self.parts.iter().find(|part| part.path() == path)
    }

    fn holds_field_data(&self, part: &SourcePart) -> bool {
        let read = || {
            self.part_xml(part)
                .is_some_and(|xml| xml.contains(FIELD_DATA))
        };
        *part.field_data.get_or_init(read)
    }

    fn holds_any_field_data(&self) -> bool {
        self.parts.iter().any(|part| self.holds_field_data(part))
    }

    /// [`Self::field_source`] of `document`, whose stories were just filled from this file, and
    /// where they are.
    pub(crate) fn field_source_of(
        &self,
        document: &EditingDoc,
        ranges: &HashMap<String, (u32, u32)>,
    ) -> Option<(String, Fills)> {
        // Whoever joins such a one fills it alike, with a number that comes from the file.
        let seed = document.client_id() >= crate::SEED_CLIENT_START;
        if seed || !self.holds_any_field_data() {
            return None;
        }
        let ranges = ranges.iter().map(|(name, range)| (name.clone(), *range));
        let fills = Fills::read(&document.yrs_doc().transact(), ranges.collect());
        let entry = self.field_source(document.yrs_doc().client_id(), &fills)?;
        Some((entry, fills))
    }

    /// What `opener` leaves in a document it filled from this file, for others to tell whether they
    /// hold the same one: 128 bits of the parts a save takes the data of fields from, of who filled
    /// it, and of where its units are. `None` for a file without such data.
    fn field_source(&self, opener: yrs::block::ClientID, fills: &Fills) -> Option<String> {
        use sha2::{Digest, Sha256};
        let parts = self.parts.iter().filter(|part| self.holds_field_data(part));
        let mut parts: Vec<_> = parts.collect();
        if parts.is_empty() {
            return None;
        }
        parts.sort_unstable_by_key(|part| &part.uri);
        let mut digest = Sha256::new();
        digest.update(opener.get().to_le_bytes());
        digest.update(fills.digest);
        for part in parts {
            // Two headers can change places without a change in either.
            digest.update((part.roots.len() as u64).to_le_bytes());
            for name in part.roots.iter().chain([&part.uri, &part.sha256]) {
                digest.update((name.len() as u64).to_le_bytes());
                digest.update(name);
            }
        }
        Some(URL_SAFE_NO_PAD.encode(&digest.finalize()[..16]))
    }

    fn part_xml(&self, part: &SourcePart) -> Option<String> {
        let package = ooxml_opc::RetainedPackage::from_bytes(self.bytes()).ok()?;
        let position = package.parts().position(|(path, _)| path == part.path())?;
        let xml = package.read(position).ok()?;
        #[cfg(test)]
        PART_XML_READS.with(|count| count.set(count.get() + 1));
        String::from_utf8(xml).ok()
    }

    /// The change on the mark of each paragraph, by part and ordinal, that holds more of that
    /// change under numbers no other change has in all of the file, parts the document never reads
    /// included; none where one of the parts cannot be read for certain.
    fn mark_changes(&self) -> &MarkChanges {
        self.mark_changes.get_or_init(|| {
            let read = || {
                let package = ooxml_opc::RetainedPackage::from_bytes(self.bytes()).ok()?;
                let list = |path: &str| path.eq_ignore_ascii_case("[Content_Types].xml");
                let list = package.parts().position(|(path, _)| list(path))?;
                let list = [("[Content_Types].xml".to_owned(), package.read(list).ok()?)];
                let types = ooxml_opc::parse_content_types(&list).ok()?;
                let (mut numbers, mut marks) = (HashMap::new(), HashMap::new());
                for (position, (path, _)) in package.parts().enumerate() {
                    let part = self.parts.iter().position(|part| part.path() == path);
                    let name = path.to_ascii_lowercase();
                    let kind = types.content_type_for(path).map(str::to_ascii_lowercase);
                    let kind = kind.as_deref().and_then(|kind| kind.split(';').next());
                    // No change stands in a list of relationships or in a picture, of any encoding.
                    let reads = match kind.map(str::trim) {
                        _ if part.is_some() => true,
                        _ if name.ends_with(".rels") => false,
                        Some(kind) if kind.starts_with("image/") => false,
                        Some(kind) if kind.ends_with("xml") => true,
                        Some(_) => name.ends_with(".xml"),
                        None => name.ends_with(".xml").then_some(true)?,
                    };
                    if !reads {
                        continue;
                    }
                    let xml = String::from_utf8(package.read(position).ok()?).ok()?;
                    for number in docx_parse::serializer::change_numbers(&xml)? {
                        *numbers.entry(number).or_insert(0) += 1;
                    }
                    let holds_change = || docx_parse::serializer::holds_change(&xml);
                    let Some(part) = part.filter(|_| holds_change()) else {
                        continue;
                    };
                    for occurrence in &self.parts[part].occurrences {
                        let change = docx_parse::serializer::change_of_mark(&xml, occurrence);
                        marks.extend(change.map(|change| ((part, occurrence.ordinal), change)));
                    }
                }
                let once = |number: &i64| numbers.get(number) == Some(&1);
                marks.retain(|_, change: &mut docx_parse::serializer::MarkChange| {
                    change.numbers.iter().all(once)
                });
                Some(marks)
            };
            read().unwrap_or_default()
        })
    }

    /// The XML the package holds for `shape`, looked for in the paragraph `key` first, then in its
    /// story's part, then anywhere. Refused when it is not found in a form that can be changed.
    pub(crate) fn shape_source(
        &self,
        story: &str,
        key: &str,
        shape: &docx_parse::shape::Shape,
    ) -> Result<String, &'static str> {
        use docx_parse::serializer::shape_edit::find_shape_sources;

        let root = crate::structured::source::story_root(story);
        let own = self
            .parts
            .iter()
            .position(|part| part.roots.iter().any(|story| story == root));
        let mut differs = false;
        let mut search = |part: usize, ordinal: Option<u32>| {
            let part = &self.parts[part];
            let Some(xml) = self.part_xml(part) else {
                return Ok(None);
            };
            let range = match ordinal {
                Some(ordinal) => {
                    let Some(at) = part.occurrence(ordinal).map(|found| found.tag.start) else {
                        return Ok(None);
                    };
                    let source = ParagraphPatchSource::new(xml);
                    let end = source.paragraph_xml(at).map_or(at, |xml| at + xml.len());
                    let sources = find_shape_sources(source.as_str(), at..end, shape);
                    differs |= sources.differs;
                    return one_source(sources.found);
                }
                None => 0..xml.len(),
            };
            let sources = find_shape_sources(&xml, range, shape);
            differs |= sources.differs;
            one_source(sources.found)
        };
        if let Some(((part, ordinal), _)) = self.view_of(key)
            && let Some(source) = search(part, Some(ordinal))?
        {
            return Ok(source);
        }
        for part in own
            .into_iter()
            .chain((0..self.parts.len()).filter(|part| Some(*part) != own))
        {
            if let Some(source) = search(part, None)? {
                if Some(part) != own && source.contains(" r:") {
                    return Err("it uses a picture or link of another part");
                }
                return Ok(source);
            }
        }
        Err(if differs {
            "the file holds it in another form"
        } else {
            "the file holds it in a form that cannot be changed"
        })
    }

    pub(crate) fn run_size_source(&self, key: &str, story: &str) -> Option<Arc<ParagraphSizes>> {
        if self.seeded.get(key)?.root != crate::structured::source::story_root(story) {
            return None;
        }
        self.view_of(key)?;
        let unchanged = self.run_size_unchanged.lock().unwrap().get(key).cloned();
        let (seed_story, fingerprint) = match unchanged {
            Some(seeded) => seeded,
            None => {
                let seeded = self.run_size_seeded.get_or_init(|| {
                    #[cfg(test)]
                    RUN_SIZE_SEEDED_SNAPSHOTS.with(|count| count.set(count.get() + 1));
                    let mut units = BTreeMap::new();
                    for (story, state) in self.seed_states() {
                        for unit in &state.units {
                            if let Some(key) = &unit.key {
                                match units.entry(key.clone()) {
                                    std::collections::btree_map::Entry::Vacant(entry) => {
                                        entry.insert(Some((story.clone(), unit.digest)));
                                    }
                                    std::collections::btree_map::Entry::Occupied(mut entry) => {
                                        entry.insert(None);
                                    }
                                }
                            }
                        }
                    }
                    units
                });
                seeded.get(key)?.clone()?
            }
        };
        if seed_story != story {
            return None;
        }
        let mut cache = self.run_size_sources.lock().unwrap();
        cache
            .entry(key.to_owned())
            .or_insert_with(|| self.collect_run_sizes(key, fingerprint).map(Arc::new))
            .clone()
    }

    /// Whether a paragraph read from the session now is what seeding recorded: no commit has
    /// landed since seeding, seed states are not yet known, and the package was opened under
    /// its own digest, so the session's stories are those a reseed would give.
    pub(crate) fn reads_as_seeded(&self, doc: &EditingDoc) -> bool {
        doc.unchanged_since_seeded()
            && !self.seed_states_initialized()
            && self.opened_under_own_digest()
    }

    #[cfg(test)]
    pub(crate) fn reseed_for_tests(&self) {
        self.seed_states();
    }

    /// Records the seeded digest of the paragraph `key` closes in `story`, read from a session
    /// for which [`Self::reads_as_seeded`] holds, where `key` closes no other paragraph, so a
    /// run size proof for it needs no seed states.
    pub(crate) fn note_seeded_run_size(&self, key: &str, story: &str, fingerprint: [u8; 32]) {
        self.run_size_unchanged
            .lock()
            .unwrap()
            .entry(key.to_owned())
            .or_insert_with(|| (story.to_owned(), fingerprint));
    }

    fn collect_run_sizes(&self, key: &str, fingerprint: [u8; 32]) -> Option<ParagraphSizes> {
        use docx_parse::xml::{ParseBudget, ParseLimits, XmlElement, parse_xml};

        fn paragraphs(node: &XmlElement, output: &mut BTreeMap<u32, XmlElement>) {
            if node.local_name() == "p"
                && let Some(ordinal) = node.paragraph_ordinal
            {
                output.insert(ordinal, node.clone());
            }
            for child in node.child_elements() {
                paragraphs(child, output);
            }
        }

        let ((part_index, ordinal), _) = self.view_of(key)?;
        let path = self.parts.get(part_index)?.path();
        let limits = ParseLimits::default();
        let mut budget = ParseBudget::new(&limits);
        budget.record_source_ordinals();
        let mut cache = self.run_size_paragraphs.lock().unwrap();
        let nodes = cache.entry(part_index).or_insert_with(|| {
            #[cfg(test)]
            RUN_SIZE_SOURCE_PARTS.with(|count| count.set(count.get() + 1));
            let mut nodes = BTreeMap::new();
            let Ok(package) = ooxml_opc::RetainedPackage::from_bytes(self.bytes()) else {
                return nodes;
            };
            let Some(index) = package.parts().position(|(name, _)| name == path) else {
                return nodes;
            };
            if let Ok(bytes) = package.read(index)
                && let Ok(document) = parse_xml(&bytes, path, &mut budget)
                && let Some(root) = document.root()
            {
                paragraphs(root, &mut nodes);
            }
            nodes
        });
        crate::bridge::run_size_provenance::paragraph_sizes(nodes.get(&ordinal)?, fingerprint)
    }

    pub(crate) fn new(
        package_sha256: String,
        bytes: PackageBytes,
        occupied: BTreeSet<u32>,
        inputs: Vec<SourcePartInput>,
        comment_references: BTreeSet<u32>,
        lowered: Vec<SeededParagraph>,
        local_defaults: bool,
    ) -> Self {
        let mut parts = Vec::new();
        let mut roots = HashMap::new();
        let mut part_of_root = HashMap::new();
        for input in inputs {
            use docx_parse::paragraph_identity as ids;
            let spots = ids::UnusualSpots::find(&input.xml);
            let plain = spots.as_ref().is_some_and(ids::UnusualSpots::is_empty);
            let collect = local_defaults && plain && input.kind == SourceStoryKind::Body;
            let (occurrences, body_tables, table_checks) =
                ids::paragraph_inventory(&input.xml, collect).unwrap_or_default();
            let part = SourcePart {
                uri: format!("/{}", input.path),
                sha256: format!("{:x}", crate::sha256::digest(input.xml.as_bytes())),
                as_written: spots.is_some(),
                spots: spots.into(),
                kind: input.kind,
                occurrences,
                body_tables,
                table_checks,
                backed: HashMap::new(),
                roots: input.roots.iter().map(|(root, _)| root.clone()).collect(),
                simple_tables: OnceLock::new(),
                holds_change: docx_parse::serializer::may_hold_unwritten(&input.xml).into(),
                unwritten: OnceLock::new(),
                field_data: input.xml.contains(FIELD_DATA).into(),
                holds_permission: holds_permission(&input.xml).into(),
            };
            for (root, item_id) in &input.roots {
                roots.insert(root.clone(), part.story(item_id.as_deref()));
                part_of_root.insert(root.clone(), parts.len());
            }
            parts.push(part);
        }
        let mut seeded = HashMap::new();
        for paragraph in lowered.into_iter().filter(|paragraph| paragraph.source) {
            let part = part_of_root.get(&paragraph.root).copied();
            let mut ordinal = None;
            if let (Some(index), Some(candidate)) = (part, paragraph.ordinal) {
                let views = parts[index].backed.entry(candidate).or_default();
                let viewed = |key: &String| {
                    seeded
                        .get(key)
                        .is_some_and(|seed: &Seeded| seed.root == paragraph.root)
                };
                if !views.iter().any(viewed) {
                    views.push(paragraph.key.clone());
                    ordinal = Some(candidate);
                }
            }
            seeded.insert(
                paragraph.key,
                Seeded {
                    root: paragraph.root,
                    part,
                    ordinal,
                    source_para_id: paragraph.source_para_id,
                },
            );
        }
        Self {
            package_sha256,
            bytes,
            parse_limits: docx_parse::ParseLimits::default(),
            fields_in_changes: docx_parse::xml::reads_fields_in_changes(),
            occupied,
            parts,
            roots,
            seeded,
            comment_references,
            seed_states: OnceLock::new(),
            seed_raw_marks: OnceLock::new(),
            #[cfg(test)]
            reseed_calls: std::sync::atomic::AtomicUsize::new(0),
            own_digest: OnceLock::new(),
            group_pictures: OnceLock::new(),
            render_theme: OnceLock::new(),
            mirror_margins: OnceLock::new(),
            mark_changes: OnceLock::new(),
            headers: OnceLock::new(),
            editor_marks: OnceLock::new(),
            run_size_sources: Mutex::new(BTreeMap::new()),
            run_size_paragraphs: Mutex::new(BTreeMap::new()),
            run_size_seeded: OnceLock::new(),
            run_size_unchanged: Mutex::new(BTreeMap::new()),
        }
    }

    fn part(&self, uri: &str) -> Option<&SourcePart> {
        self.parts.iter().find(|part| part.uri == uri)
    }

    fn simple_table<'a>(
        &self,
        index: usize,
        ordinal: u32,
        load_xml: impl FnOnce() -> Option<&'a str>,
    ) -> bool {
        let part = &self.parts[index];
        part.simple_tables
            .get_or_init(|| {
                load_xml()
                    .and_then(|xml| Self::simple_table_paragraphs(part, xml))
                    .unwrap_or_default()
            })
            .contains(&ordinal)
    }

    /// Whether a section's end stays with the last part of its paragraph when that is split: where
    /// one person has the document open and [`Self::keeps_joined_ends`]. An earlier version that
    /// shares the document gives both parts the section's end.
    pub(crate) fn keeps_section_ends(&self) -> bool {
        self.fields_in_changes && self.keeps_joined_ends()
    }

    /// Whether a section's end stays with its paragraph when another is joined to it: where the
    /// file holds no mark that says who may edit, which no story holds.
    pub(crate) fn keeps_joined_ends(&self) -> bool {
        !*self.editor_marks.get_or_init(|| {
            self.parts.iter().any(|part| {
                self.part_xml(part)
                    .is_none_or(|xml| xml.contains("permStart") || xml.contains("permEnd"))
            })
        })
    }

    /// Whether the file holds only text in the paragraph `key`, or no such paragraph.
    pub(crate) fn holds_only_text(&self, key: &str) -> bool {
        let source = self.seeded.get(key);
        let source = source.and_then(|seed| seed.part.zip(seed.ordinal));
        source.is_none_or(|(part, ordinal)| {
            self.source_paragraph(&self.parts[part], ordinal)
                .is_some_and(|xml| holds_only_text(&xml))
        })
    }

    fn source_paragraph(&self, part: &SourcePart, ordinal: u32) -> Option<String> {
        let start = part.occurrence(ordinal)?.tag.start;
        let xml = self.part_xml(part)?;
        let span = docx_parse::element_span(&xml[start..], &[])?;
        Some(xml[start..][span].to_owned())
    }

    fn simple_table_paragraphs(part: &SourcePart, xml: &str) -> Option<BTreeSet<u32>> {
        let spans = docx_parse::paragraph_identity::simple_table_spans(xml)?;
        Some(
            part.occurrences
                .iter()
                .filter(|occurrence| {
                    spans
                        .iter()
                        .any(|span| span.contains(&occurrence.tag.start))
                })
                .map(|occurrence| occurrence.ordinal)
                .collect(),
        )
    }

    fn reference(&self, part: &SourcePart, ordinal: u32) -> SourceParagraphRef {
        SourceParagraphRef {
            package_sha256: self.package_sha256.clone(),
            part_uri: part.uri.clone(),
            paragraph_ordinal: ordinal,
        }
    }

    /// Source paragraphs no seeded story holds, in package order.
    fn unbacked(&self) -> impl Iterator<Item = (usize, &ParagraphOccurrence)> {
        self.parts.iter().enumerate().flat_map(|(index, part)| {
            part.occurrences
                .iter()
                .filter(move |occurrence| !part.backed.contains_key(&occurrence.ordinal))
                .map(move |occurrence| (index, occurrence))
        })
    }

    /// The part and occurrence `key` was seeded from, and the rank of its
    /// view among the stories sharing the part, the first seeded first.
    fn view_of(&self, key: &str) -> Option<((usize, u32), usize)> {
        let seed = self.seeded.get(key)?;
        let (part, ordinal) = seed.part.zip(seed.ordinal)?;
        let rank = self.parts[part]
            .backed
            .get(&ordinal)?
            .iter()
            .position(|view| view == key)?;
        Some(((part, ordinal), rank))
    }

    /// Drops the paragraphs whose source holds markup the session does not: a permission
    /// marker, or a tracked format change of the paragraph mark.
    pub(crate) fn retain_modelled(&self, paragraphs: &mut HashMap<String, String>) {
        let mut parts: HashMap<usize, Option<String>> = HashMap::new();
        paragraphs.retain(|_, key| {
            let Some(((index, ordinal), _)) = self.view_of(key) else {
                return true;
            };
            let part = &self.parts[index];
            let xml = parts.entry(index).or_insert_with(|| self.part_xml(part));
            let paragraph = xml.as_deref().and_then(|xml| {
                let mut occurrences = part.occurrences.iter();
                let occurrence = occurrences.find(|occurrence| occurrence.ordinal == ordinal)?;
                let rest = xml.get(occurrence.tag.start..)?;
                rest.get(docx_parse::serializer::element_span(rest, &[])?)
            });
            paragraph.is_some_and(|paragraph| {
                !["permStart", "permEnd", "rPrChange"]
                    .iter()
                    .any(|name| paragraph.contains(name))
            })
        });
    }

    /// Keeps, of the paragraphs that view one occurrence, the first-ranked.
    fn first_views<'a>(&self, pilcrows: impl Iterator<Item = &'a Pilcrow>) -> Vec<&'a Pilcrow> {
        let mut kept: Vec<&Pilcrow> = Vec::new();
        let mut viewed: HashMap<(usize, u32), (usize, usize)> = HashMap::new();
        for pilcrow in pilcrows {
            if let Some((occurrence, rank)) = self.view_of(&pilcrow.key) {
                match viewed.entry(occurrence) {
                    Entry::Occupied(mut entry) => {
                        let (best, at) = *entry.get();
                        if rank < best {
                            kept[at] = pilcrow;
                            entry.insert((rank, at));
                        }
                        continue;
                    }
                    Entry::Vacant(entry) => {
                        entry.insert((rank, kept.len()));
                    }
                }
            }
            kept.push(pilcrow);
        }
        kept
    }

    /// Whether `key` names the paragraph seeded from this package, rather than a copy.
    fn seeds(&self, key: &str, id: u32) -> bool {
        self.seeded
            .get(key)
            .and_then(|seed| seed.source_para_id.as_deref())
            .and_then(parse_paragraph_id)
            == Some(id)
    }

    /// Every story as seeded; see [`StoryState`].
    fn seed_states(&self) -> &HashMap<String, Arc<StoryState>> {
        self.seed_states_or(|| self.reseeded(false))
    }

    /// [`Self::seed_states`], taken from `seeded` when not yet known: what a session's stories
    /// hold while unchanged since it seeded them from this package, which seeding a scratch
    /// document again would only repeat.
    fn seed_states_or(
        &self,
        seeded: impl FnOnce() -> SeedStates,
    ) -> &HashMap<String, Arc<StoryState>> {
        if let Some(seeded) = self.seed_states.get() {
            return &seeded.stories;
        }
        let seeded = seeded();
        &self.seed_states.get_or_init(|| seeded).stories
    }

    /// Whether the package was opened under its own digest, the one seeding it again derives
    /// paragraph IDs from.
    fn opened_under_own_digest(&self) -> bool {
        *self
            .own_digest
            .get_or_init(|| crate::seed::package_digest(&self.bytes) == self.package_sha256)
    }

    /// Runs `read` so that it reads a package as this one was read when it was opened.
    pub(crate) fn as_opened<R>(&self, read: impl FnOnce() -> R) -> R {
        docx_parse::xml::with_fields_in_changes(self.fields_in_changes, read)
    }

    fn reseeded(&self, selective: bool) -> SeedStates {
        #[cfg(test)]
        self.reseed_calls.fetch_add(1, Ordering::Relaxed);
        let scratch = EditingDoc::new(0);
        let seeded = self.as_opened(|| {
            crate::seed::seed_stories_with_limits(&scratch, &self.bytes, &self.parse_limits)
        });
        if seeded.is_err() {
            return SeedStates::default();
        }
        let txn = scratch.yrs_doc().transact();
        let stories = story_states_within(&scratch, &txn, None).unwrap_or_default();
        let mut seeded = scratch.live_save_seed_states(stories);
        seeded.raw_marks = selective.then(|| scratch.save_raw_marks(&txn));
        seeded.fills = (scratch.source_metadata())
            .filter(|_| (scratch.source_index()).is_some_and(|file| file.holds_any_field_data()))
            .map(|metadata| Fills::read(&txn, metadata.seed_identities()));
        seeded
    }

    pub(crate) fn before_first_comment(&self) -> Option<BTreeSet<String>> {
        let seed = self.seed_states.get_or_init(|| self.reseeded(true));
        let body = seed.stories.get("body")?;
        let first = body.units.iter().position(|u| !u.markers.is_empty())?;
        Some(
            body.units[..first]
                .iter()
                .filter_map(|u| u.key.clone())
                .collect(),
        )
    }

    pub(crate) fn patch_table_styles(&self) -> &crate::seed::PatchTableStyles {
        self.seed_states();
        &self
            .seed_states
            .get()
            .expect("seed states initialized")
            .patch_table_styles
    }
}

/// The retained source package: its bytes, and their digest when known,
/// until an identity read needs the index.
pub(crate) enum SourcePackage {
    Pending(PackageBytes, Option<String>),
    Ready(Arc<SourceIndex>),
}

fn one_source(mut found: Vec<String>) -> Result<Option<String>, &'static str> {
    found.dedup();
    match found.len() {
        0 => Ok(None),
        1 => Ok(found.pop()),
        _ => Err("the file holds more than one like it"),
    }
}

pub(crate) fn source_index(source: &Mutex<Option<SourcePackage>>) -> Option<Arc<SourceIndex>> {
    let mut source = source.lock().unwrap();
    let index = match source.as_ref()? {
        SourcePackage::Ready(index) => return Some(Arc::clone(index)),
        SourcePackage::Pending(bytes, digest) => {
            crate::seed::source_index(bytes.clone(), digest.clone())
                .ok()
                .map(Arc::new)
        }
    };
    *source = index.clone().map(SourcePackage::Ready);
    index
}

/// What a save projects from one story, compared with the story as seeded
/// to decide whether its part saves as its source bytes.
#[derive(Debug, PartialEq)]
struct StoryState {
    root: String,
    /// Digest of every segment the projection reads: see [`story_fingerprint`].
    fingerprint: [u8; 32],
    /// The story's paragraphs, each with the segments up to and including its pilcrow.
    units: Vec<UnitState>,
    /// Where each comment anchored in the story starts and ends, carets and
    /// ranges over embeds included: the projection's comment markers.
    comments: BTreeMap<String, Vec<(u32, u32)>>,
}

impl StoryState {
    fn ordinals<'a>(&'a self, source: &'a SourceIndex) -> impl Iterator<Item = u32> + 'a {
        (self.units.iter()).filter_map(|unit| match source.view_of(unit.key.as_deref()?)? {
            ((_, ordinal), 0) => Some(ordinal),
            _ => None,
        })
    }
}

impl StoryState {
    fn same_commented_suffix(&self, other: &Self) -> bool {
        let Some(first) = self.units.iter().position(|unit| !unit.markers.is_empty()) else {
            return false;
        };
        let endpoints = self.comments.values().map(Vec::len).sum::<usize>() * 2;
        self.units.len() == other.units.len()
            && self
                .comments
                .iter()
                .map(|(id, ranges)| (id, ranges.len()))
                .eq(other.comments.iter().map(|(id, ranges)| (id, ranges.len())))
            && self
                .units
                .iter()
                .map(|unit| unit.markers.len())
                .sum::<usize>()
                == endpoints
            && self
                .units
                .iter()
                .zip(&other.units)
                .enumerate()
                .all(|(index, (was, now))| {
                    was.markers == now.markers && (index < first || was.same_projection(now))
                })
    }

    fn same_projection(&self, other: &Self) -> bool {
        self.root == other.root
            && self.fingerprint == other.fingerprint
            && self.comments == other.comments
            && self.units.len() == other.units.len()
            && self
                .units
                .iter()
                .zip(&other.units)
                .all(|(unit, other)| unit.same_projection(other))
    }
}

#[derive(Default)]
pub(crate) struct StoryStateCache {
    generation: u64,
    media: Option<Arc<docx_parse::media::MediaTable>>,
    entries: HashMap<String, CachedStoryState>,
}

struct CachedStoryState {
    revision: u64,
    state: Arc<StoryState>,
    pending_trim: bool,
}

impl StoryStateCache {
    pub(crate) fn clear(&mut self) {
        *self = Self {
            generation: self.generation.wrapping_add(1),
            ..Self::default()
        };
    }

    fn has_media(&self, media: &Option<Arc<docx_parse::media::MediaTable>>) -> bool {
        match (&self.media, media) {
            (Some(before), Some(now)) => Arc::ptr_eq(before, now),
            (None, None) => true,
            _ => false,
        }
    }

    fn retain_patch_segments(
        &mut self,
        seeded: &HashMap<String, Arc<StoryState>>,
        by_key: &UnitIndex<'_>,
    ) {
        if !self.entries.values().any(|cached| cached.pending_trim) {
            return;
        }
        if !by_key.unique {
            return;
        }
        for (story, cached) in &mut self.entries {
            if !cached.pending_trim {
                continue;
            }
            if let Some(seed) = seeded.get(story) {
                if Arc::ptr_eq(&cached.state, seed) {
                    cached.pending_trim = false;
                    continue;
                }
                if cached.state.same_projection(seed) {
                    cached.state = Arc::clone(seed);
                    cached.pending_trim = false;
                    continue;
                }
            }
            let Some(state) = Arc::get_mut(&mut cached.state) else {
                continue;
            };
            for unit in &mut state.units {
                if let Some((_, seed)) = unit.key.as_deref().and_then(|key| by_key.get(key))
                    && unit.digest == seed.digest
                    && unit.content_digest == seed.content_digest
                {
                    if unit.same_projection(seed) {
                        unit.projection = Arc::clone(&seed.projection);
                    }
                    unit.segments = None;
                }
            }
            cached.pending_trim = false;
        }
    }

    pub(crate) fn evict_root_changes(
        cache: &Mutex<Self>,
        txn: &TransactionMut<'_>,
        events: &yrs::types::Events,
    ) {
        for event in events.iter() {
            if let Event::Map(event) = event
                && event.path().is_empty()
            {
                let mut cache = cache.lock().unwrap();
                for story in event.keys(txn).keys() {
                    cache.entries.remove(story.as_ref());
                }
            }
        }
    }
}

/// One paragraph's segments in a story, or the segments after its last pilcrow.
#[derive(Clone, Debug)]
struct UnitState {
    projection: Arc<UnitProjection>,
    segments: Option<Vec<crate::StorySegment>>,
    /// Where its pilcrow stands in the story, which is not a part of what the unit holds.
    end: u32,
}

impl PartialEq for UnitState {
    fn eq(&self, other: &Self) -> bool {
        self.projection == other.projection && self.segments == other.segments
    }
}

#[derive(Clone, Debug, PartialEq)]
struct UnitProjection {
    /// The session key of the pilcrow closing the unit.
    key: Option<String>,
    /// Digest of all the unit's segments.
    digest: [u8; 32],
    /// Digest of its table and block content control embeds, which open their own blocks.
    blocks: [u8; 32],
    block_content: Vec<serde_json::Value>,
    single_leading_block: bool,
    /// Where those embeds stand in the unit.
    block_places: Vec<u32>,
    content_digest: [u8; 32],
    /// The same without the breaks that stand ahead of its line.
    line_digest: [u8; 32],
    section_digest: [u8; 32],
    closes_section: bool,
    /// Whether the unit holds anything besides those embeds and its pilcrow.
    inline: bool,
    markers: Vec<(u32, String, bool)>,
}

impl std::ops::Deref for UnitState {
    type Target = UnitProjection;

    fn deref(&self) -> &Self::Target {
        &self.projection
    }
}

impl UnitState {
    /// Whether nothing but page and column breaks stands in it.
    fn holds_breaks_alone(&self) -> bool {
        use sha2::Digest as _;
        let nothing: [u8; 32] = sha2::Sha256::new().finalize().into();
        self.inline && !self.has_blocks() && self.line_digest == nothing
    }

    fn same_projection(&self, other: &Self) -> bool {
        self.projection.same_projection(&other.projection)
    }

    fn same_except_runs(&self, other: &Self) -> bool {
        self.key == other.key
            && self.blocks == other.blocks
            && self
                .retained_digest()
                .is_some_and(|digest| Some(digest) == other.retained_digest())
    }

    fn retained_digest(&self) -> Option<[u8; 32]> {
        let mut digest = UnitDigest::default();
        let mut bytes = Vec::new();
        let mut section = Vec::new();
        for segment in self.segments.as_ref()? {
            if !matches!(segment.content, crate::SegmentContent::Text(_)) {
                segment_digested(segment, &mut bytes, &mut section);
                digest.segment(&bytes);
            }
        }
        Some(digest.finish())
    }

    fn from_projection(
        projection: UnitProjection,
        segments: Vec<crate::StorySegment>,
        seeded: Option<&UnitIndex<'_>>,
        end: u32,
    ) -> Self {
        let seed = seeded
            .and_then(|seeded| projection.key.as_deref().and_then(|key| seeded.get(key)))
            .map(|(_, unit)| *unit);
        let segments = if seed.is_some_and(|seed| {
            projection.digest == seed.digest && projection.content_digest == seed.content_digest
        }) {
            None
        } else {
            Some(segments)
        };
        let projection = match seed {
            Some(seed) if projection.same_projection(&seed.projection) => {
                Arc::clone(&seed.projection)
            }
            _ => {
                #[cfg(test)]
                UNIT_PROJECTIONS.with(|count| count.set(count.get() + 1));
                Arc::new(projection)
            }
        };
        Self {
            projection,
            segments,
            end,
        }
    }

    fn has_blocks(&self) -> bool {
        use sha2::{Digest, Sha256};
        self.blocks != <[u8; 32]>::from(Sha256::new().finalize())
    }
}

impl UnitProjection {
    fn same_projection(&self, other: &Self) -> bool {
        self.key == other.key
            && self.digest == other.digest
            && self.blocks == other.blocks
            && self.content_digest == other.content_digest
            && self.line_digest == other.line_digest
            && self.section_digest == other.section_digest
            && self.inline == other.inline
    }
}

#[derive(Clone, Copy)]
struct SaveSeeds<'a> {
    stories: &'a HashMap<String, Arc<StoryState>>,
    units: &'a UnitIndex<'a>,
}

#[cfg(test)]
impl EditingDoc {
    /// Plans a save over story states that hold every segment, and says how many body paragraphs
    /// have a new page number, whether the cache still waits to drop the segments it does not
    /// need, and how many paragraphs keep theirs.
    pub(crate) fn segments_kept_by_a_save_plan(&self) -> (usize, bool, usize) {
        self.save_story_states.lock().unwrap().clear();
        story_states(self);
        let mut numbers = None;
        self.paragraph_save_plan_with_local_provenance(
            true,
            &mut 0,
            Some(&mut numbers),
            false,
            true,
        );
        let cache = self.save_story_states.lock().unwrap();
        let body = &cache.entries["body"];
        let kept = body
            .state
            .units
            .iter()
            .filter(|unit| unit.segments.is_some());
        let numbers = numbers.map_or(0, |numbers| numbers.paragraphs.len());
        (numbers, body.pending_trim, kept.count())
    }
}

#[cfg(test)]
fn story_states(doc: &EditingDoc) -> HashMap<String, Arc<StoryState>> {
    let txn = doc.yrs_doc().transact();
    story_states_in(doc, &txn, None)
}

fn story_states_in(
    doc: &EditingDoc,
    txn: &Transaction<'_>,
    seeded: Option<SaveSeeds<'_>>,
) -> HashMap<String, Arc<StoryState>> {
    #[cfg(test)]
    if doc.save_story_cache_disabled.load(Ordering::Relaxed) {
        return story_states_within(doc, txn, None).unwrap_or_default();
    }
    let compacted = seeded.is_some_and(|seeded| seeded.units.unique);
    let scan = doc.committed_scan(txn);
    let revisions: Vec<_> = {
        let revisions = doc.story_revisions.lock().unwrap();
        scan.stories
            .iter()
            .map(|story| revisions.stamped.get(story.as_str()).copied())
            .collect()
    };
    let media = doc.media_table();
    let comments = scan
        .stories
        .iter()
        .map(|story| crate::canonical::story_comment_anchors(txn, story));
    let inputs: Vec<_> = scan.stories.iter().zip(revisions).zip(comments).collect();
    let mut states = HashMap::new();
    let mut missing = Vec::new();
    let generation = {
        let mut cache = doc.save_story_states.lock().unwrap();
        if !cache.has_media(&media) {
            cache.clear();
            cache.media = media.clone();
        }
        cache
            .entries
            .retain(|story, _| scan.stories.binary_search(story).is_ok());
        for ((story, revision), comments) in inputs {
            if let Some(cached) = cache.entries.get(story)
                && revision == Some(cached.revision)
                && cached.state.root == scan.root(story)
                && cached.state.comments == comments
            {
                states.insert(story.clone(), Arc::clone(&cached.state));
            } else {
                cache.entries.remove(story);
                missing.push((story, revision, comments));
            }
        }
        cache.generation
    };
    let mut computed = Vec::new();
    for (story, revision, comments) in missing {
        let Some((fingerprint, units, same_seed)) =
            story_fingerprint_for_save(doc, txn, story, &comments, &mut None, seeded)
        else {
            continue;
        };
        let seed = seeded.and_then(|seeded| seeded.stories.get(story));
        let state = match seed {
            Some(seed)
                if same_seed
                    && fingerprint == seed.fingerprint
                    && seed.root == scan.root(story)
                    && seed.comments == comments =>
            {
                Arc::clone(seed)
            }
            _ => Arc::new(StoryState {
                root: scan.root(story).to_owned(),
                fingerprint,
                units,
                comments,
            }),
        };
        if let Some(revision) = revision {
            computed.push((story, revision));
        }
        states.insert(story.clone(), state);
    }
    if computed.is_empty() {
        return states;
    }
    let current_scan = doc.committed_scan(txn);
    let current_media = doc.media_table();
    let current_revisions: Vec<_> = {
        let revisions = doc.story_revisions.lock().unwrap();
        computed
            .iter()
            .map(|(story, _)| revisions.stamped.get(story.as_str()).copied())
            .collect()
    };
    let validated: Vec<_> = computed
        .into_iter()
        .zip(current_revisions)
        .filter_map(|((story, revision), current)| {
            let state = &states[story];
            (current == Some(revision)
                && current_scan.stories.binary_search(story).is_ok()
                && state.root == current_scan.root(story)
                && crate::canonical::story_comment_anchors(txn, story) == state.comments)
                .then_some((story, revision))
        })
        .collect();
    let mut cache = doc.save_story_states.lock().unwrap();
    if cache.generation != generation
        || !cache.has_media(&media)
        || !cache.has_media(&current_media)
    {
        return states;
    }
    for (story, revision) in validated {
        let state = &states[story];
        if let Some(cached) = cache.entries.get(story)
            && cached.revision == revision
            && cached.state.root == state.root
            && cached.state.comments == state.comments
        {
            states.insert(story.clone(), Arc::clone(&cached.state));
        } else {
            cache.entries.insert(
                story.clone(),
                CachedStoryState {
                    revision,
                    state: Arc::clone(state),
                    pending_trim: !compacted,
                },
            );
        }
    }
    states
}

/// [`story_states_in`] within `budget` bytes, when given one, of media URLs
/// written and of segment text held, each counted at every use; `None` once
/// it runs out.
fn story_states_within(
    doc: &EditingDoc,
    txn: &Transaction<'_>,
    mut budget: Option<usize>,
) -> Option<HashMap<String, Arc<StoryState>>> {
    let (scan, mut comments) = {
        let scan = doc.committed_scan(txn);
        let comments: HashMap<String, BTreeMap<String, Vec<(u32, u32)>>> = scan
            .stories
            .iter()
            .map(|story| {
                let anchors = crate::canonical::story_comment_anchors(txn, story);
                (story.clone(), anchors)
            })
            .collect();
        (scan, comments)
    };
    let mut states = HashMap::new();
    for story in &scan.stories {
        let comments = comments.remove(story).unwrap_or_default();
        let fingerprint = story_fingerprint_within(doc, txn, story, &comments, &mut budget);
        if budget == Some(0) {
            return None;
        }
        let Some((fingerprint, units)) = fingerprint else {
            continue;
        };
        let root = scan.root(story).to_owned();
        let state = Arc::new(StoryState {
            root,
            fingerprint,
            units,
            comments,
        });
        states.insert(story.clone(), state);
    }
    Some(states)
}

fn ordered(value: &Any) -> serde_json::Value {
    match value {
        Any::Map(map) => ordered_map(map.iter()),
        Any::Array(values) => serde_json::Value::Array(values.iter().map(ordered).collect()),
        value => serde_json::to_value(value).unwrap_or(serde_json::Value::Null),
    }
}

fn ordered_map<'a>(entries: impl Iterator<Item = (&'a String, &'a Any)>) -> serde_json::Value {
    let sorted: BTreeMap<&String, serde_json::Value> =
        entries.map(|(key, value)| (key, ordered(value))).collect();
    serde_json::Value::Object(
        sorted
            .into_iter()
            .map(|(key, value)| (key.clone(), value))
            .collect(),
    )
}

/// The pilcrow key that is display state, no part of what a save compares or writes.
const DISPLAY_ONLY: &str = crate::list_definitions::LIST_LEVEL_INDENTS;

/// `segment` as the `[content, attributes]` value a unit keeps for a block embed, map keys sorted.
fn segment_value(segment: &crate::StorySegment) -> serde_json::Value {
    let content = match &segment.content {
        crate::SegmentContent::Text(text) => serde_json::json!({ "text": text }),
        crate::SegmentContent::Pilcrow(properties) => {
            let saved = properties
                .values
                .iter()
                .filter(|(key, _)| key.as_str() != DISPLAY_ONLY);
            serde_json::json!({ "pilcrow": ordered_map(saved) })
        }
        crate::SegmentContent::OtherEmbed { kind, payload } => {
            serde_json::json!({ "embed": kind, "payload": ordered_map(payload.iter()) })
        }
    };
    serde_json::json!([content, ordered_map(segment.attributes.iter())])
}

/// Writes into `entry` the JSON of [`segment_value`], and into `section` the JSON of that value
/// with its pilcrow's section properties left out, or with a null pilcrow when it has none,
/// byte for byte as `serde_json` writes them, without building either value.
/// The bytes of text and strings `segment` holds, each counted at every use:
/// about what [`segment_canonical`] copies of it.
fn segment_text_len(segment: &crate::StorySegment) -> usize {
    let content = match &segment.content {
        crate::SegmentContent::Text(text) => text.len(),
        crate::SegmentContent::Pilcrow(properties) => entries_text_len(&properties.values),
        crate::SegmentContent::OtherEmbed { payload, .. } => entries_text_len(payload),
    };
    content.saturating_add(entries_text_len(&segment.attributes))
}

fn entries_text_len<'a>(entries: impl IntoIterator<Item = (&'a String, &'a Any)>) -> usize {
    entries.into_iter().fold(0, |total, (key, value)| {
        total
            .saturating_add(key.len())
            .saturating_add(any_text_len(value))
    })
}

fn any_text_len(value: &Any) -> usize {
    match value {
        Any::String(text) => text.len(),
        Any::Buffer(bytes) => bytes.len(),
        Any::Array(items) => items
            .iter()
            .fold(0, |total, item| total.saturating_add(any_text_len(item))),
        Any::Map(map) => entries_text_len(map.iter()),
        _ => 8,
    }
}

fn segment_canonical(segment: &crate::StorySegment, entry: &mut Vec<u8>, section: &mut Vec<u8>) {
    entry.clear();
    section.clear();
    match &segment.content {
        crate::SegmentContent::Text(text) => {
            entry.extend_from_slice(b"[{\"text\":");
            write_canonical_str(entry, text);
            entry.push(b'}');
            write_canonical_attributes(entry, segment);
            section.extend_from_slice(b"[{\"pilcrow\":null,");
            section.extend_from_slice(&entry[2..]);
        }
        crate::SegmentContent::OtherEmbed { kind, payload } => {
            entry.extend_from_slice(b"[{\"embed\":");
            write_canonical_str(entry, kind);
            entry.extend_from_slice(b",\"payload\":");
            write_canonical_map(entry, payload.iter(), &[]);
            let end = entry.len();
            entry.push(b'}');
            write_canonical_attributes(entry, segment);
            section.extend_from_slice(&entry[..end]);
            section.extend_from_slice(b",\"pilcrow\":null");
            section.extend_from_slice(&entry[end..]);
        }
        crate::SegmentContent::Pilcrow(properties) => {
            entry.extend_from_slice(b"[{\"pilcrow\":");
            write_canonical_map(entry, properties.values.iter(), &[DISPLAY_ONLY]);
            let end = entry.len();
            entry.push(b'}');
            write_canonical_attributes(entry, segment);
            section.extend_from_slice(b"[{\"pilcrow\":");
            write_canonical_map(
                section,
                properties.values.iter(),
                &[
                    "sectPr",
                    "_sectionProperties",
                    "sectionBreakType",
                    DISPLAY_ONLY,
                ],
            );
            section.extend_from_slice(&entry[end..]);
        }
    }
}

/// The canonical length above which a segment goes into the digests of its unit as a digest.
const LONG_SEGMENT: usize = 256;

/// [`segment_canonical`] as the digests of a unit take it, with the canonical length of `entry`:
/// several take the same bytes, so those of a long segment are hashed once for them all.
fn segment_digested(
    segment: &crate::StorySegment,
    entry: &mut Vec<u8>,
    section: &mut Vec<u8>,
) -> usize {
    segment_canonical(segment, entry, section);
    let length = entry.len();
    let shorten = |bytes: &mut Vec<u8>| {
        if bytes.len() > LONG_SEGMENT {
            let digest = crate::sha256::digest(&*bytes);
            bytes.clear();
            bytes.push(b'#');
            bytes.extend_from_slice(&digest);
        }
    };
    let same = !matches!(segment.content, crate::SegmentContent::Pilcrow(_)) || entry == section;
    shorten(entry);
    if same && length > LONG_SEGMENT {
        section.clone_from(entry);
    } else {
        shorten(section);
    }
    length
}

fn write_canonical_attributes(out: &mut Vec<u8>, segment: &crate::StorySegment) {
    out.push(b',');
    write_canonical_map(out, segment.attributes.iter(), &[]);
    out.push(b']');
}

fn write_canonical_str(out: &mut Vec<u8>, value: &str) {
    serde_json::to_writer(&mut *out, value).expect("JSON writes to a Vec");
}

/// Writes `entries` but those in `skip` as a JSON object, in key order.
fn write_canonical_map<'a>(
    out: &mut Vec<u8>,
    entries: impl Iterator<Item = (&'a String, &'a Any)>,
    skip: &[&str],
) {
    let mut sorted: Vec<_> = entries
        .filter(|(key, _)| !skip.contains(&key.as_str()))
        .collect();
    sorted.sort_unstable_by_key(|(key, _)| *key);
    out.push(b'{');
    for (index, (key, value)) in sorted.into_iter().enumerate() {
        if index > 0 {
            out.push(b',');
        }
        write_canonical_str(out, key);
        out.push(b':');
        write_canonical(out, value);
    }
    out.push(b'}');
}

/// Writes the JSON of [`ordered`] of `value`.
fn write_canonical(out: &mut Vec<u8>, value: &Any) {
    match value {
        Any::Map(map) => write_canonical_map(out, map.iter(), &[]),
        Any::Array(values) => {
            out.push(b'[');
            for (index, value) in values.iter().enumerate() {
                if index > 0 {
                    out.push(b',');
                }
                write_canonical(out, value);
            }
            out.push(b']');
        }
        value => serde_json::to_writer(&mut *out, value).expect("JSON writes to a Vec"),
    }
}

/// Embed payload keys, per embed kind, that only steer display. Saves never write them, so they
/// never mark a paragraph changed.
const DISPLAY_ONLY_KEYS: &[(&str, &[&str])] = &[
    ("image", &["horizontalRule"]),
    ("opaqueDrawing", &["preview", "previews", "textBoxJson"]),
];

fn display_only_keys(kind: &str) -> &'static [&'static str] {
    DISPLAY_ONLY_KEYS
        .iter()
        .find(|(listed, _)| *listed == kind)
        .map_or(&[], |(_, keys)| keys)
}

/// The embed kind of the payload held under `key` in a map: an item's `payload` takes the item's
/// `embedKind` or `kind`, and an opaque drawing's `preview` / `previews` are pictures.
fn nested_kind<'a>(parent: Option<&str>, key: &str, item_kind: Option<&'a str>) -> Option<&'a str> {
    match key {
        "payload" => item_kind,
        "preview" | "previews" if parent == Some("opaqueDrawing") => Some("image"),
        _ => None,
    }
}

/// `value`, the payload of a `kind` embed when `kind` is set, without its [`DISPLAY_ONLY_KEYS`]
/// at any depth; `None` when it holds none. Payloads inside JSON strings are not inspected.
fn without_display_only_keys(kind: Option<&str>, value: &Any) -> Option<Any> {
    match value {
        Any::Array(items) => {
            let stripped: Vec<_> = items
                .iter()
                .map(|item| without_display_only_keys(kind, item))
                .collect();
            stripped.iter().any(Option::is_some).then(|| {
                Any::Array(
                    items
                        .iter()
                        .zip(stripped)
                        .map(|(item, stripped)| stripped.unwrap_or_else(|| item.clone()))
                        .collect(),
                )
            })
        }
        Any::Map(map) => {
            let mut stripped: Option<HashMap<String, Any>> = None;
            let removed = kind.map_or(&[][..], display_only_keys);
            for key in removed {
                if map.contains_key(*key) {
                    stripped.get_or_insert_with(|| (**map).clone()).remove(*key);
                }
            }
            let item_kind = ["embedKind", "kind"]
                .iter()
                .find_map(|key| match map.get(*key) {
                    Some(Any::String(kind)) => Some(&**kind),
                    _ => None,
                });
            for (key, child) in map
                .iter()
                .filter(|(key, _)| !removed.contains(&key.as_str()))
            {
                if let Some(child) =
                    without_display_only_keys(nested_kind(kind, key, item_kind), child)
                {
                    stripped
                        .get_or_insert_with(|| (**map).clone())
                        .insert(key.clone(), child);
                }
            }
            stripped.map(|map| Any::Map(Arc::new(map)))
        }
        _ => None,
    }
}

/// Removes [`DISPLAY_ONLY_KEYS`] from every embed payload, including the embeds nested in content
/// control content, field result projections and opaque drawing previews, before hashing.
fn strip_display_only_keys(segments: &mut [crate::StorySegment]) {
    for segment in segments {
        let crate::SegmentContent::OtherEmbed { kind, payload } = &mut segment.content else {
            continue;
        };
        for key in display_only_keys(kind) {
            payload.remove(*key);
        }
        for (key, value) in payload.iter_mut() {
            if let Some(stripped) =
                without_display_only_keys(nested_kind(Some(kind.as_str()), key, None), value)
            {
                *value = stripped;
            }
        }
    }
}

/// Each paragraph's [`UnitState`], hashing its save segments with media tokens expanded, map
/// keys sorted and nulls kept, and the starts and ends of the `comments` anchored in it relative
/// to its first segment; and the SHA-256 of those digests in order.
/// [`EditingDoc::story_segments`] already excludes paragraph identities.
#[cfg(test)]
fn story_fingerprint(
    doc: &EditingDoc,
    story: &str,
    comments: &BTreeMap<String, Vec<(u32, u32)>>,
) -> Option<([u8; 32], Vec<UnitState>)> {
    let txn = doc.yrs_doc().transact();
    story_fingerprint_within(doc, &txn, story, comments, &mut None)
}

#[cfg(test)]
thread_local! {
    pub(crate) static STORY_FINGERPRINTS: std::cell::Cell<usize> = const {
        std::cell::Cell::new(0)
    };
    static UNIT_PROJECTIONS: std::cell::Cell<usize> = const {
        std::cell::Cell::new(0)
    };
    static PART_XML_READS: std::cell::Cell<usize> = const {
        std::cell::Cell::new(0)
    };
    /// The lines a save asks for to tell where their breaks are.
    static BREAK_LINES: std::cell::Cell<usize> = const {
        std::cell::Cell::new(0)
    };
    pub(crate) static RUN_SIZE_FINGERPRINTS: std::cell::Cell<usize> = const {
        std::cell::Cell::new(0)
    };
    pub(crate) static RUN_SIZE_SOURCE_PARTS: std::cell::Cell<usize> = const {
        std::cell::Cell::new(0)
    };
    pub(crate) static RUN_SIZE_SEEDED_SNAPSHOTS: std::cell::Cell<usize> = const {
        std::cell::Cell::new(0)
    };
}

#[derive(Default)]
struct UnitDigest(sha2::Sha256);

impl UnitDigest {
    fn segment(&mut self, bytes: &[u8]) {
        use sha2::Digest;
        self.0.update(bytes);
        self.0.update(b"\n");
    }

    fn marker(&mut self, relative: u32, key: &str, end: bool) -> Option<Vec<u8>> {
        use sha2::Digest;
        let bytes = serde_json::to_vec(&(relative, key, end)).ok()?;
        self.0.update(&bytes);
        Some(bytes)
    }

    fn finish(self) -> [u8; 32] {
        use sha2::Digest;
        self.0.finalize().into()
    }
}

fn run_size_media(value: &Any) -> bool {
    match value {
        Any::String(value) => value.contains("media:"),
        Any::Array(values) => values.iter().any(run_size_media),
        Any::Map(values) => values.values().any(run_size_media),
        _ => false,
    }
}

pub(crate) fn run_size_fingerprint<'a>(
    segments: impl Iterator<Item = crate::StorySegment>,
    markers: impl Iterator<Item = (u32, &'a str, bool)>,
) -> Option<[u8; 32]> {
    #[cfg(test)]
    RUN_SIZE_FINGERPRINTS.with(|count| count.set(count.get() + 1));
    let mut segments: Vec<_> = segments.collect();
    strip_display_only_keys(&mut segments);
    let mut digest = UnitDigest::default();
    let mut bytes = Vec::new();
    let mut section = Vec::new();
    let mut closed = false;
    for segment in segments {
        if closed || segment.attributes.values().any(run_size_media) {
            return None;
        }
        match &segment.content {
            crate::SegmentContent::Pilcrow(properties) => {
                if properties.values.values().any(run_size_media) {
                    return None;
                }
                closed = true;
            }
            crate::SegmentContent::OtherEmbed { kind, payload } => {
                if kind != "field" || payload.values().any(run_size_media) {
                    return None;
                }
            }
            _ => {}
        }
        segment_digested(&segment, &mut bytes, &mut section);
        digest.segment(&bytes);
    }
    if !closed {
        return None;
    }
    for (relative, key, end) in markers {
        digest.marker(relative, key, end)?;
    }
    Some(digest.finish())
}

/// Each paragraph's [`UnitState`] and the SHA-256 of their digests in order,
/// hashing the story's save segments with media tokens expanded; takes the
/// media URLs it writes and the segment text it hashes off `budget` when
/// given one, which it leaves at `Some(0)` once spent.
fn story_fingerprint_within(
    doc: &EditingDoc,
    txn: &Transaction<'_>,
    story: &str,
    comments: &BTreeMap<String, Vec<(u32, u32)>>,
    budget: &mut Option<usize>,
) -> Option<([u8; 32], Vec<UnitState>)> {
    story_fingerprint_for_save(doc, txn, story, comments, budget, None)
        .map(|(fingerprint, units, _)| (fingerprint, units))
}

fn story_fingerprint_for_save(
    doc: &EditingDoc,
    txn: &Transaction<'_>,
    story: &str,
    comments: &BTreeMap<String, Vec<(u32, u32)>>,
    budget: &mut Option<usize>,
    seeded: Option<SaveSeeds<'_>>,
) -> Option<([u8; 32], Vec<UnitState>, bool)> {
    let mut fingerprint = StoryFingerprint::start(
        doc,
        txn,
        story,
        comments,
        *budget,
        seeded,
        PRIME_SLICE_SEGMENTS,
    )?;
    fingerprint.advance(txn, budget, usize::MAX)?;
    fingerprint.finish()
}

/// What a [`EditingDoc::prime_save_seed_states_slice`] call left: seed states known, more
/// slices to go, or a prime this session declines.
#[derive(Clone, Copy, Debug, PartialEq, Eq)]
pub enum PrimeSlice {
    Known,
    Pending,
    Declined,
}

/// Story segments read per slice.
const PRIME_SLICE_SEGMENTS: usize = 512;
/// What reading and closing a story, and taking each segment apart, count against a slice's
/// `max_bytes`, beside the canonical bytes digested.
const PRIME_STORY_COST: usize = 1024;
const PRIME_SEGMENT_COST: usize = 64;
/// The product worker's save seed caps (`residentEngineWorker.ts`).
#[cfg_attr(not(test), allow(dead_code))]
const SAVE_SEED_MAX_PARAGRAPHS: u32 = 4096;
#[cfg_attr(not(test), allow(dead_code))]
const SAVE_SEED_MAX_INFLATED_BYTES: u32 = 16 * 1024 * 1024;

/// A save seed state prime in progress between slices.
pub(crate) struct PrimeProgress {
    epoch: u64,
    max_paragraphs: u32,
    phase: PrimePhase,
    budget: Option<usize>,
    stories: std::collections::VecDeque<String>,
    roots: HashMap<String, String>,
    anchors: HashMap<String, crate::canonical::CommentAnchors>,
    comments: HashMap<String, BTreeMap<String, Vec<(u32, u32)>>>,
    states: HashMap<String, Arc<StoryState>>,
    current: Option<(String, StoryFingerprint<'static>)>,
    scan: Option<ScanBuilder>,
    kept: HashMap<String, Vec<crate::PendingSegment>>,
}

/// The setup step a prime takes next.
#[derive(Clone, Copy, Debug, PartialEq, Eq)]
enum PrimePhase {
    Scan,
    Anchors,
    Stories,
}

/// A story's [`story_fingerprint_for_save`], taken a few segments at a time.
struct StoryFingerprint<'a> {
    story: String,
    seeded: Option<SaveSeeds<'a>>,
    cursor: crate::StorySegmentCursor,
    vanished: bool,
    chunk: usize,
    media: Option<Arc<docx_parse::media::MediaTable>>,
    urls: crate::media::SegmentDataUrls,
    text: usize,
    segments: std::vec::IntoIter<crate::StorySegment>,
    boundaries: std::iter::Peekable<std::vec::IntoIter<(u32, String, bool)>>,
    units: Vec<UnitState>,
    unit: UnitDigest,
    blocks: sha2::Sha256,
    block_content: Vec<serde_json::Value>,
    inline_content: sha2::Sha256,
    /// The same without the breaks ahead of the current line, if there are any.
    line_content: Option<sha2::Sha256>,
    /// Whether anything of the current line but the blocks and breaks ahead of it was digested.
    line_begun: bool,
    section_content: sha2::Sha256,
    inline: bool,
    unit_segments: Vec<crate::StorySegment>,
    markers: Vec<(u32, String, bool)>,
    block_positions: Vec<u32>,
    start: u32,
    position: u32,
    bytes: Vec<u8>,
    section_bytes: Vec<u8>,
    /// The cost charged over every [`Self::advance`] call, counted as each segment goes in.
    charged: u64,
}

impl<'a> StoryFingerprint<'a> {
    fn start(
        doc: &EditingDoc,
        txn: &Transaction<'_>,
        story: &str,
        comments: &BTreeMap<String, Vec<(u32, u32)>>,
        budget: Option<usize>,
        seeded: Option<SaveSeeds<'a>>,
        chunk: usize,
    ) -> Option<Self> {
        let cursor = || doc.story_segment_cursor_in(txn, story).ok();
        Self::start_from(doc, story, comments, budget, seeded, chunk, cursor)
    }

    /// [`Self::start`] over the segments `cursor` gives.
    fn start_from(
        doc: &EditingDoc,
        story: &str,
        comments: &BTreeMap<String, Vec<(u32, u32)>>,
        budget: Option<usize>,
        seeded: Option<SaveSeeds<'a>>,
        chunk: usize,
        cursor: impl FnOnce() -> Option<crate::StorySegmentCursor>,
    ) -> Option<Self> {
        use sha2::Digest;
        #[cfg(test)]
        STORY_FINGERPRINTS.with(|count| count.set(count.get() + 1));
        let cursor = cursor()?;
        let mut boundaries: Vec<(u32, String, bool)> = comments
            .iter()
            .flat_map(|(key, anchors)| {
                anchors.iter().flat_map(move |(start, end)| {
                    [(*start, key.clone(), false), (*end, key.clone(), true)]
                })
            })
            .collect();
        boundaries.sort_unstable();
        Some(Self {
            story: story.to_owned(),
            seeded,
            cursor,
            vanished: false,
            chunk: chunk.max(1),
            media: doc.media_table(),
            urls: crate::media::SegmentDataUrls::new(budget),
            text: 0,
            segments: Vec::new().into_iter(),
            boundaries: boundaries.into_iter().peekable(),
            units: Vec::new(),
            unit: UnitDigest::default(),
            blocks: sha2::Sha256::new(),
            block_content: Vec::new(),
            inline_content: sha2::Sha256::new(),
            line_content: None,
            line_begun: false,
            section_content: sha2::Sha256::new(),
            inline: false,
            unit_segments: Vec::new(),
            markers: Vec::new(),
            block_positions: Vec::new(),
            start: 0,
            position: 0,
            bytes: Vec::new(),
            section_bytes: Vec::new(),
            charged: 0,
        })
    }

    /// Digests segments until about `max_bytes` canonical bytes went in, answering whether every
    /// segment did and how many bytes this call digested; `None` where the whole story yields
    /// none.
    fn advance(
        &mut self,
        txn: &Transaction<'_>,
        budget: &mut Option<usize>,
        max_bytes: usize,
    ) -> Option<(bool, usize)> {
        use sha2::Digest;
        let seeded_units = self
            .seeded
            .map(|seeded| seeded.units)
            .filter(|units| units.unique);
        let mut digested = 0usize;
        while let Some(segment) = self.next_segment(txn, budget)? {
            let segment_bytes =
                segment_digested(&segment, &mut self.bytes, &mut self.section_bytes)
                    + PRIME_SEGMENT_COST;
            digested = digested.saturating_add(segment_bytes);
            self.charged = self.charged.saturating_add(segment_bytes as u64);
            self.unit.segment(&self.bytes);
            self.section_content.update(&self.section_bytes);
            self.section_content.update(b"\n");
            let block = matches!(&segment.content, crate::SegmentContent::OtherEmbed { kind, .. }
                if matches!(kind.as_str(), "table" | "blockSdt"));
            if !block {
                self.inline_content.update(&self.bytes);
                self.inline_content.update(b"\n");
                if !self.line_begun && breaks::is_break(&segment) {
                    self.line_content.get_or_insert_default();
                } else {
                    if let Some(line) = &mut self.line_content {
                        line.update(&self.bytes);
                        line.update(b"\n");
                    }
                    self.line_begun = !matches!(segment.content, crate::SegmentContent::Pilcrow(_));
                }
            }
            self.position += match &segment.content {
                crate::SegmentContent::Text(text) => {
                    u32::try_from(text.encode_utf16().count()).ok()?
                }
                _ => 1,
            };
            if block {
                self.block_positions.push(self.position - self.start - 1);
            } else {
                self.unit_segments.push(segment.clone());
            }
            match &segment.content {
                crate::SegmentContent::Pilcrow(properties) => {
                    let position = self.position;
                    while let Some((at, key, end)) =
                        self.boundaries.next_if(|(at, ..)| *at < position)
                    {
                        let marker = self.unit.marker(at - self.start, &key, end)?;
                        let relative = at - self.start;
                        let excluded =
                            self.block_positions.partition_point(|&at| at < relative) as u32;
                        self.markers.push((relative - excluded, key, end));
                        self.section_content.update(&marker);
                        self.inline_content.update(&marker);
                        if let Some(line) = &mut self.line_content {
                            line.update(&marker);
                        }
                    }
                    self.start = self.position;
                    let content = std::mem::take(&mut self.inline_content).finalize().into();
                    let line = self.line_content.take();
                    let single_leading_block = self.block_positions == [0];
                    let block_places = std::mem::take(&mut self.block_positions);
                    self.units.push(UnitState::from_projection(
                        UnitProjection {
                            key: Some(properties.para_id.clone()),
                            digest: std::mem::take(&mut self.unit).finish(),
                            blocks: std::mem::take(&mut self.blocks).finalize().into(),
                            block_content: std::mem::take(&mut self.block_content),
                            single_leading_block,
                            block_places,
                            content_digest: content,
                            line_digest: line.map_or(content, |line| line.finalize().into()),
                            section_digest: std::mem::take(&mut self.section_content)
                                .finalize()
                                .into(),
                            closes_section: crate::ops::closes_section(&properties.values),
                            inline: std::mem::take(&mut self.inline),
                            markers: std::mem::take(&mut self.markers),
                        },
                        std::mem::take(&mut self.unit_segments),
                        seeded_units,
                        self.position - 1,
                    ));
                }
                crate::SegmentContent::OtherEmbed { kind, .. }
                    if matches!(kind.as_str(), "table" | "blockSdt") =>
                {
                    self.blocks.update(&self.bytes);
                    self.blocks.update(b"\n");
                    self.block_content.push(segment_value(&segment));
                }
                _ => self.inline = true,
            }
            if digested >= max_bytes {
                let done = self.segments.as_slice().is_empty() && self.cursor.is_empty();
                return Some((done, digested));
            }
        }
        Some((true, digested))
    }

    /// The story's next segment, ready to digest.
    fn next_segment(
        &mut self,
        txn: &Transaction<'_>,
        budget: &mut Option<usize>,
    ) -> Option<Option<crate::StorySegment>> {
        if self.segments.as_slice().is_empty() {
            let Some(mut chunk) = self.cursor.next_chunk(txn, self.chunk) else {
                self.vanished = true;
                return None;
            };
            if chunk.is_empty() {
                return Some(None);
            }
            strip_display_only_keys(&mut chunk);
            if let Some(media) = self.media.clone() {
                self.urls.write(&mut chunk, &media);
                if self.urls.failed() || self.urls.spent() {
                    return self.decline(txn, budget);
                }
            }
            self.segments = chunk.into_iter();
        }
        let Some(segment) = self.segments.next() else {
            return Some(None);
        };
        if let Some(left) = self.urls.budget() {
            let text = self.text.saturating_add(segment_text_len(&segment));
            let Some(rest) = left.checked_sub(text) else {
                return self.decline(txn, budget);
            };
            self.text = text;
            *budget = Some(rest);
        }
        Some(Some(segment))
    }

    /// Ends a story that yields nothing.
    fn decline(
        &mut self,
        txn: &Transaction<'_>,
        budget: &mut Option<usize>,
    ) -> Option<Option<crate::StorySegment>> {
        if budget.is_none() {
            return None;
        }
        if let Some(media) = self.media.clone() {
            while !self.urls.spent() {
                let Some(mut chunk) = self.cursor.next_chunk(txn, self.chunk) else {
                    self.vanished = true;
                    return None;
                };
                if chunk.is_empty() {
                    break;
                }
                strip_display_only_keys(&mut chunk);
                self.urls.write(&mut chunk, &media);
            }
        }
        *budget = Some(match self.urls.budget() {
            Some(left) if self.urls.failed() => left,
            _ => 0,
        });
        None
    }

    fn finish(mut self) -> Option<([u8; 32], Vec<UnitState>, bool)> {
        use sha2::{Digest, Sha256};
        let seeded_units = self
            .seeded
            .map(|seeded| seeded.units)
            .filter(|units| units.unique);
        for (at, key, end) in self.boundaries.by_ref() {
            let marker = self.unit.marker(at.saturating_sub(self.start), &key, end)?;
            let relative = at.saturating_sub(self.start);
            let excluded = self.block_positions.partition_point(|&at| at < relative) as u32;
            self.markers
                .push((relative.saturating_sub(excluded), key, end));
            self.section_content.update(&marker);
            self.inline_content.update(&marker);
            if let Some(line) = &mut self.line_content {
                line.update(&marker);
            }
        }
        let trailing = self.unit.finish();
        let empty: [u8; 32] = Sha256::new().finalize().into();
        let content = self.inline_content.finalize().into();
        let line = self.line_content;
        let mut units = self.units;
        if trailing != empty {
            units.push(UnitState::from_projection(
                UnitProjection {
                    key: None,
                    digest: trailing,
                    blocks: self.blocks.finalize().into(),
                    block_content: self.block_content,
                    single_leading_block: self.block_positions == [0],
                    block_places: self.block_positions,
                    content_digest: content,
                    line_digest: line.map_or(content, |line| line.finalize().into()),
                    section_digest: self.section_content.finalize().into(),
                    closes_section: false,
                    inline: self.inline,
                    markers: self.markers,
                },
                self.unit_segments,
                seeded_units,
                self.position,
            ));
        }
        let mut hasher = Sha256::new();
        let seed = self
            .seeded
            .and_then(|seeded| seeded.stories.get(&self.story));
        let mut same_seed = seed.is_some_and(|seed| seed.units.len() == units.len());
        for (index, unit) in units.iter().enumerate() {
            hasher.update(unit.digest);
            same_seed = same_seed
                && seed.is_some_and(|seed| {
                    Arc::ptr_eq(&unit.projection, &seed.units[index].projection)
                });
        }
        Some((hasher.finalize().into(), units, same_seed))
    }
}

#[cfg(all(test, feature = "wasm"))]
pub(crate) fn assert_seed_states_match_a_reseed(doc: &EditingDoc, label: &str) {
    let source = doc.source_index().expect(label);
    let seeded = source.seed_states();
    let reseeded = source.reseeded(false).stories;
    assert_eq!(seeded.len(), reseeded.len(), "{label}");
    for (story, was) in &reseeded {
        let is = &seeded[story];
        assert!(
            was.root == is.root
                && was.fingerprint == is.fingerprint
                && was.comments == is.comments
                && was.units == is.units,
            "{label}: {story}"
        );
    }
}

fn valid(value: Option<String>) -> Option<String> {
    value.filter(|value| parse_paragraph_id(value).is_some())
}

/// Base for a repaired session key, derived from its mark's CRDT identity.
fn derived_key(map: &MapRef) -> String {
    match AsRef::<Branch>::as_ref(map).id() {
        BranchID::Nested(id) => format!("{}~{}", id.client, id.clock),
        BranchID::Root(name) => name.to_string(),
    }
}

fn occurrence_owner(part: &SourcePart, ordinal: u32) -> String {
    format!("{}#{ordinal}", part.uri)
}

struct Pilcrow {
    story: String,
    key: String,
    map: MapRef,
    allocated: Option<String>,
    source: Option<String>,
    synthetic: bool,
    /// It stands in the place of other blocks, whose bookmarks are its own now.
    replaces: bool,
    /// The paragraph holds text or inline content, not only block embeds.
    content: bool,
}

impl Pilcrow {
    fn read<T: ReadTxn>(story: &str, map: MapRef, txn: &T) -> Self {
        Self {
            story: story.to_owned(),
            key: map_string(&map, txn, PARA_ID).unwrap_or_default(),
            allocated: valid(map_string(&map, txn, OOXML_PARA_ID)),
            source: valid(map_string(&map, txn, SOURCE_PARA_ID)),
            synthetic: map_string(&map, txn, PARA_ORIGIN).as_deref() == Some(SYNTHETIC),
            replaces: map.contains_key(txn, crate::ops::table::REPLACED_BLOCKS),
            content: false,
            map,
        }
    }

    fn session_ref(&self) -> ParagraphRef {
        ParagraphRef::Session {
            story: self.story.clone(),
            para_id: self.key.clone(),
        }
    }

    /// The ID it saves with, and whether it is the source ID seeding recorded.
    fn saved_id(&self, source: Option<&SourceIndex>) -> Option<(String, bool)> {
        self.allocated
            .clone()
            .map(|id| (id, false))
            .or_else(|| self.source.clone().map(|id| (id, true)))
            .or_else(|| {
                valid(source?.seeded.get(&self.key)?.source_para_id.clone()).map(|id| (id, true))
            })
    }
}

/// How many paragraphs each session key closes across every story.
pub(crate) fn paragraph_key_counts<T: ReadTxn>(txn: &T) -> HashMap<String, usize> {
    let mut counts = HashMap::new();
    for pilcrow in Scan::new(txn).pilcrows {
        *counts.entry(pilcrow.key).or_insert(0) += 1;
    }
    counts
}

/// Every story and pilcrow, stories in sorted order, plus each nested story's parent.
pub(crate) struct Scan {
    stories: Vec<String>,
    pilcrows: Vec<Pilcrow>,
    parents: HashMap<String, String>,
}

impl Scan {
    fn new<T: ReadTxn>(txn: &T) -> Self {
        let mut scan = Self {
            stories: Vec::new(),
            pilcrows: Vec::new(),
            parents: HashMap::new(),
        };
        let Some(stories) = txn.get_map(STORIES) else {
            return scan;
        };
        let mut texts: Vec<(String, TextRef)> = crate::live_stories(&stories, txn)
            .filter_map(|(id, value)| match value {
                Out::YText(text) => Some((id.to_string(), text)),
                _ => None,
            })
            .collect();
        crate::sort::sort_by(&mut texts, &|left, right| left.0.cmp(&right.0));
        for (story, text) in texts {
            let mut content = false;
            for diff in text.diff(txn, YChange::identity) {
                ooxml_opc::progress::tick();
                let Out::YMap(map) = diff.insert else {
                    content = true;
                    continue;
                };
                match map_string(&map, txn, KIND_KEY).as_deref() {
                    Some(crate::PILCROW_KIND) => {
                        let mut pilcrow = Pilcrow::read(&story, map, txn);
                        pilcrow.content = std::mem::take(&mut content);
                        scan.pilcrows.push(pilcrow);
                    }
                    Some("table") => {
                        let Some(Out::Any(Any::Array(rows))) = map.get(txn, "rows") else {
                            continue;
                        };
                        for row in rows.iter() {
                            let Any::Map(row) = row else { continue };
                            let Some(Any::Array(cells)) = row.get("cells") else {
                                continue;
                            };
                            for cell in cells.iter() {
                                if let Any::Map(cell) = cell
                                    && let Some(Any::String(child)) = cell.get("story")
                                {
                                    scan.parents.insert(child.to_string(), story.clone());
                                }
                            }
                        }
                    }
                    Some("blockSdt") => {
                        if let Some(child) = map_string(&map, txn, "story") {
                            scan.parents.insert(child, story.clone());
                        }
                    }
                    _ => content = true,
                }
            }
            scan.stories.push(story);
        }
        scan
    }

    /// The root story a story is nested in, itself when it is a root.
    fn root<'a>(&'a self, mut story: &'a str) -> &'a str {
        for _ in 0..=self.parents.len() {
            match self.parents.get(story) {
                Some(parent) => story = parent,
                None => break,
            }
        }
        story
    }
}

/// A [`Pilcrow`] read in an earlier slice, its map held as a hook.
struct HookedPilcrow {
    story: String,
    key: String,
    hook: yrs::Hook<MapRef>,
    allocated: Option<String>,
    source: Option<String>,
    synthetic: bool,
    replaces: bool,
    content: bool,
}

impl HookedPilcrow {
    fn new(pilcrow: Pilcrow) -> Self {
        Self {
            hook: yrs::SharedRef::hook(&pilcrow.map),
            story: pilcrow.story,
            key: pilcrow.key,
            allocated: pilcrow.allocated,
            source: pilcrow.source,
            synthetic: pilcrow.synthetic,
            replaces: pilcrow.replaces,
            content: pilcrow.content,
        }
    }

    fn resolve<T: ReadTxn>(self, txn: &T) -> Option<Pilcrow> {
        Some(Pilcrow {
            map: self.hook.get(txn)?,
            story: self.story,
            key: self.key,
            allocated: self.allocated,
            source: self.source,
            synthetic: self.synthetic,
            replaces: self.replaces,
            content: self.content,
        })
    }
}

/// [`Scan::new`] taken a few segments at a time, holding no yrs reference between calls.
struct ScanBuilder {
    stories: Vec<String>,
    next: usize,
    current: Option<Vec<crate::PendingSegment>>,
    position: usize,
    content: bool,
    pilcrows: Vec<HookedPilcrow>,
    parents: HashMap<String, String>,
    kept: HashMap<String, Vec<crate::PendingSegment>>,
}

impl ScanBuilder {
    fn new<T: ReadTxn>(txn: &T) -> Self {
        let mut stories: Vec<String> = match txn.get_map(STORIES) {
            Some(stories) => crate::live_stories(&stories, txn)
                .filter(|(_, value)| matches!(value, Out::YText(_)))
                .map(|(id, _)| id.to_string())
                .collect(),
            None => Vec::new(),
        };
        crate::sort::sort_by(&mut stories, &|left, right| left.cmp(right));
        Self {
            stories,
            next: 0,
            current: None,
            position: 0,
            content: false,
            pilcrows: Vec::new(),
            parents: HashMap::new(),
            kept: HashMap::new(),
        }
    }

    /// Scans up to `limit` segments, answering whether all are; `None` once one fails to resolve.
    fn advance<T: ReadTxn>(&mut self, txn: &T, limit: usize) -> Option<bool> {
        let mut left = limit;
        while let Some(story) = self.stories.get(self.next) {
            if left == 0 {
                return Some(false);
            }
            if self.current.is_none() {
                let Out::YText(text) = txn.get_map(STORIES)?.get(txn, story)? else {
                    return None;
                };
                let diff = text.diff(txn, YChange::identity);
                self.current = Some(diff.into_iter().map(crate::PendingSegment::new).collect());
                self.position = 0;
                self.content = false;
            }
            let segments = self.current.as_deref().unwrap_or_default();
            while left > 0 {
                let Some(segment) = segments.get(self.position) else {
                    break;
                };
                ooxml_opc::progress::tick();
                self.position += 1;
                left -= 1;
                let Some(hook) = segment.map_hook() else {
                    self.content = true;
                    continue;
                };
                let map = hook.get(txn)?;
                match map_string(&map, txn, KIND_KEY).as_deref() {
                    Some(crate::PILCROW_KIND) => {
                        let mut pilcrow = Pilcrow::read(story, map, txn);
                        pilcrow.content = std::mem::take(&mut self.content);
                        self.pilcrows.push(HookedPilcrow::new(pilcrow));
                    }
                    Some("table") => {
                        let Some(Out::Any(Any::Array(rows))) = map.get(txn, "rows") else {
                            continue;
                        };
                        for row in rows.iter() {
                            let Any::Map(row) = row else { continue };
                            let Some(Any::Array(cells)) = row.get("cells") else {
                                continue;
                            };
                            for cell in cells.iter() {
                                if let Any::Map(cell) = cell
                                    && let Some(Any::String(child)) = cell.get("story")
                                {
                                    self.parents.insert(child.to_string(), story.clone());
                                }
                            }
                        }
                    }
                    Some("blockSdt") => {
                        if let Some(child) = map_string(&map, txn, "story") {
                            self.parents.insert(child, story.clone());
                        }
                    }
                    _ => self.content = true,
                }
            }
            if self.position < segments.len() {
                return Some(false);
            }
            let segments = self.current.take().unwrap_or_default();
            self.kept.insert(story.clone(), segments);
            self.next += 1;
        }
        Some(true)
    }

    /// The scan and each story's segments; `None` when a pilcrow's map no longer resolves.
    fn finish<T: ReadTxn>(
        self,
        txn: &T,
    ) -> Option<(Scan, HashMap<String, Vec<crate::PendingSegment>>)> {
        let pilcrows = self
            .pilcrows
            .into_iter()
            .map(|pilcrow| pilcrow.resolve(txn))
            .collect::<Option<Vec<_>>>()?;
        let scan = Scan {
            stories: self.stories,
            pilcrows,
            parents: self.parents,
        };
        Some((scan, self.kept))
    }
}

/// The [`Scan`] of the last committed state read, with the epoch it was read at.
#[derive(Default)]
pub(crate) struct ScanCache(Mutex<Option<(u64, Arc<Scan>)>>);

struct Claim {
    owner: String,
    origin: ParagraphIdOrigin,
    published: bool,
}

fn claims<T: ReadTxn>(txn: &T) -> HashMap<u32, Vec<Claim>> {
    let mut claims: HashMap<u32, Vec<Claim>> = HashMap::new();
    let Some(map) = txn.get_map(PARAGRAPH_IDS) else {
        return claims;
    };
    for (key, value) in map.iter(txn) {
        let Some((id, owner)) = key.split_once('/') else {
            continue;
        };
        let (Some(id), Out::Any(Any::Map(value))) = (parse_paragraph_id(id), value) else {
            continue;
        };
        claims.entry(id).or_default().push(Claim {
            owner: owner.to_owned(),
            origin: match value.get("origin") {
                Some(Any::String(origin)) => ParagraphIdOrigin::parse(origin),
                _ => ParagraphIdOrigin::Authored,
            },
            published: matches!(value.get("published"), Some(Any::Bool(true))),
        });
    }
    claims
}

/// The most fields of deleted lines that are looked for behind an undo.
const UNDONE_FIELDS: usize = 64;

pub(crate) use docx_parse::serializer::TAKEN_OVER;

/// Where the pilcrows of the story stand, in order.
fn line_ends(state: &StoryState) -> Vec<u32> {
    let lines = state.units.iter().filter(|unit| unit.key.is_some());
    let mut ends: Vec<u32> = lines.map(|unit| unit.end).collect();
    ends.sort_unstable();
    ends
}

/// Where the words of an opened line begin, behind the tables and content controls in front of
/// them, with the ends of the story's lines in `ends`.
fn words_start(line: &UnitState, segments: &[crate::StorySegment], ends: &[u32]) -> Option<u32> {
    let before = ends.partition_point(|before| *before < line.end);
    let start = match before.checked_sub(1) {
        Some(before) => ends[before].checked_add(1)?,
        None => 0,
    };
    let start = start.checked_add(u32::try_from(line.block_content.len()).ok()?)?;
    let width = units_width(segments);
    (start.checked_add(width)? == line.end).then_some(start)
}

/// Where the fields stand among the words of a line.
fn line_fields(segments: &[crate::StorySegment]) -> impl Iterator<Item = u32> {
    let mut end = 0;
    let places = segments.iter().map(move |segment| {
        let at = end;
        end += units_width(std::slice::from_ref(segment));
        (at, segment)
    });
    places.filter_map(|(at, segment)| {
        // The reference of a comment is an element of this kind too, and no field in the source.
        let crate::SegmentContent::OtherEmbed { kind, payload } = &segment.content else {
            return None;
        };
        let model = payload.get("modelKind");
        let field = matches!(model, Some(yrs::Any::String(model)) if &**model == "field");
        (kind == "field" && field).then_some(at)
    })
}

/// What an embed of a line holds that is one of its fields, those in the result of another one
/// aside.
fn held_field(segment: &crate::StorySegment) -> Option<&BTreeMap<String, yrs::Any>> {
    // The reference of a comment is an element of this kind too, and no field in the source.
    let crate::SegmentContent::OtherEmbed { kind, payload } = &segment.content else {
        return None;
    };
    let model = payload.get("modelKind");
    let field = matches!(model, Some(yrs::Any::String(model)) if &**model == "field");
    let inside = segment.attributes.contains_key("fieldResult");
    (kind == "field" && field && !inside).then_some(payload)
}

/// Whether `part` was opened with a field, which spares the others a look into its source.
fn holds_field(seeded: &HashMap<String, Arc<StoryState>>, part: &SourcePart) -> bool {
    let stories = part_stories(seeded, part).into_values();
    let lines = stories.flat_map(|story| &story.units);
    let mut words = lines.filter_map(|line| line.segments.as_deref()).flatten();
    words.any(|segment| held_field(segment).is_some())
}

/// A line of a story: where its pilcrow stands, and each of the embeds among its words, with what
/// one holds that is a field.
struct LineEmbeds<'a> {
    key: &'a str,
    end: u32,
    embeds: Vec<(u32, Option<&'a BTreeMap<String, yrs::Any>>)>,
    /// Whether each field stands free: in no link, which may write it as words, and in no change.
    free: bool,
}

impl<'a> LineEmbeds<'a> {
    /// The lines of a story in their order.
    fn read(state: &'a StoryState, seeded_units: &UnitIndex<'a>) -> Option<Vec<Self>> {
        let lines = state.units.iter();
        let lines = lines.filter_map(|line| Some((line.key.as_deref()?, line)));
        let mut lines: Vec<_> = lines.collect();
        lines.sort_unstable_by_key(|(_, line)| line.end);
        let mut start = 0;
        let read = |(key, line): (&'a str, &'a UnitState)| {
            // One that reads as it was opened holds no segments of its own.
            let same = || seeded_units.get(key)?.1.segments.as_deref();
            let segments = line.segments.as_deref().or_else(same)?;
            let (mut embeds, mut words, mut free) = (Vec::new(), 0, true);
            for segment in segments {
                if matches!(segment.content, crate::SegmentContent::OtherEmbed { .. }) {
                    let blocks = line.block_places.iter();
                    let at = blocks.fold(words, |at, block| at + u32::from(*block <= at));
                    let field = held_field(segment);
                    let mut around = ["hyperlink", "ins", "del"].iter();
                    free &=
                        field.is_none() || !around.any(|key| segment.attributes.contains_key(*key));
                    embeds.push((start + at, field));
                }
                words += units_width(std::slice::from_ref(segment));
            }
            let end = start + words + u32::try_from(line.block_places.len()).ok()?;
            start = line.end.checked_add(1)?;
            let line = Self {
                key,
                end,
                embeds,
                free,
            };
            (end + 1 == start).then_some(line)
        };
        lines.into_iter().map(read).collect()
    }

    fn fields(&self) -> impl Iterator<Item = (usize, u32, &'a BTreeMap<String, yrs::Any>)> {
        let embeds = self.embeds.iter().enumerate();
        embeds.filter_map(|(at, (place, field))| Some((at, *place, (*field)?)))
    }
}

/// Which lines of `now` still hold each embed that one was opened with, and no other: they end with
/// the pilcrow that one was opened with, behind the one that stood in front of it. Units never
/// change their order, so theirs is the same. This spares the others the walk to each field.
fn embeds_in_place<'a>(
    was: &[LineEmbeds<'_>],
    now: &'a [LineEmbeds<'a>],
    opened_at: impl Fn(&str) -> Option<u32>,
    lives: impl Fn(u32) -> bool,
) -> HashMap<usize, &'a LineEmbeds<'a>> {
    let mut in_place = HashMap::new();
    let mut front = Some(0);
    for line in now {
        let end = opened_at(line.key);
        let at = end.and_then(|end| was.binary_search_by_key(&end, |line| line.end).ok());
        if let Some(at) = at.filter(|_| front == at)
            && was[at].embeds.len() == line.embeds.len()
            && was[at].embeds.iter().all(|(place, _)| lives(*place))
        {
            in_place.insert(at, line);
        }
        front = at.map(|at| at + 1);
    }
    in_place
}

/// Which fields of the opened part the fields of a line are, by the keys of the lines, and the
/// ordinals of the lines that hold another one than they were opened with. A field is told by its
/// unit, one of the `fills` this session wrote, or one its own undo brought back: so it does not
/// matter what it shows, nor what stands around it. Only of a line whose fields are all known, and
/// stand free in it, anything is said.
fn field_origins<'a, 't, T: ReadTxn + 't>(
    part: &SourcePart,
    [seeded, live]: [&'a HashMap<String, Arc<StoryState>>; 2],
    [seeded_units, live_units]: [&UnitIndex<'a>; 2],
    fills: HashMap<&str, crate::provenance::Fill>,
    mark: impl Fn(&str) -> Option<yrs::ID>,
    positions: impl FnOnce() -> &'t crate::provenance::UnitPositions<'t, T>,
) -> (
    Vec<(String, docx_parse::serializer::FieldOrigins)>,
    Vec<(u32, docx_parse::serializer::FieldOrigins)>,
) {
    if fills.is_empty() || !seeded_units.unique || !live_units.unique {
        return Default::default();
    }
    let positions = positions();
    let ordinals = part.backed.iter();
    let ordinals = ordinals.filter_map(|(ordinal, keys)| Some((keys.first()?.as_str(), *ordinal)));
    let ordinals: HashMap<_, _> = ordinals.collect();
    let live = part_stories(live, part);
    let (mut stories, mut here, mut gone) = (Vec::new(), HashMap::new(), Vec::new());
    for (story, was) in part_stories(seeded, part) {
        let read = |state| LineEmbeds::read(state, seeded_units);
        let now = live.get(story).map_or(Some(Vec::new()), |now| read(now));
        let (Some(fill), Some(was), Some(now)) = (fills.get(story.as_str()), read(was), now) else {
            continue;
        };
        let lives = |place| fill.unit(place).is_some_and(|unit| positions.lives(unit));
        let in_place = embeds_in_place(&was, &now, |key| fill.place(mark(key)?), lives);
        for (at, line) in was.iter().enumerate() {
            let ordinal = ordinals.get(line.key).copied();
            let count = line.fields().count() as u32;
            for (rank, (embed, place, holds)) in (0..).zip(line.fields()) {
                let Some(ordinal) = ordinal else {
                    continue;
                };
                let origin = (ordinal, rank, count);
                let unit = fill.unit(place).filter(|_| !now.is_empty());
                let walk = || positions.stands(story, unit?, false);
                let at = in_place.get(&at).map(|line| line.embeds[embed].0);
                if let Some(at) = at.or_else(walk) {
                    here.insert((story.as_str(), at), origin);
                } else if let Some(unit) = unit {
                    gone.push((origin, (story.as_str(), unit), holds));
                }
            }
        }
        stories.push((story.as_str(), now));
    }
    let lines = || {
        let lines = stories.iter();
        lines.flat_map(|(story, now)| now.iter().map(move |line| (*story, line)))
    };
    // An undo brings a field back as another unit, which its session knows.
    if !gone.is_empty() {
        let spelled = |holds: &BTreeMap<String, Any>| {
            let mut spelled = Vec::new();
            write_canonical_map(&mut spelled, holds.iter(), &[]);
            spelled
        };
        let fields = lines().flat_map(|(story, line)| line.fields().map(move |at| (story, at)));
        let unknown = fields.filter(|(story, (_, place, _))| !here.contains_key(&(*story, *place)));
        let unknown: HashSet<_> = unknown.map(|(_, (.., holds))| spelled(holds)).collect();
        gone.retain(|(.., holds)| !unknown.is_empty() && unknown.contains(&spelled(holds)));
        for (origin, (story, unit), _) in gone {
            if let Some(at) = positions.stands(story, unit, true) {
                here.insert((story, at), origin);
            }
        }
    }
    let (mut known, mut others) = (Vec::new(), Vec::new());
    for (story, line) in lines().filter(|(_, line)| line.free) {
        let fields = line.fields();
        let fields = fields.map(|(_, place, _)| here.get(&(story, place)).copied());
        let Some(fields) = fields
            .collect::<Option<Vec<_>>>()
            .filter(|fields| !fields.is_empty())
        else {
            continue;
        };
        let ordinal = ordinals.get(line.key).copied();
        let mut ranks = (0..).zip(&fields);
        let own = ranks.all(|(rank, (of, at, _))| (Some(*of), *at) == (ordinal, rank));
        let origins = docx_parse::serializer::FieldOrigins {
            part: part.path().to_owned(),
            fields,
        };
        if let Some(ordinal) = ordinal.filter(|_| !own) {
            others.push((ordinal, origins.clone()));
        }
        known.push((line.key.to_owned(), origins));
    }
    (known, others)
}

/// The paragraphs added to a document since its source filled it, told by their claims.
struct MadeParagraphs<'a> {
    /// Those still in the document, by story.
    live: HashMap<&'a str, usize>,
    /// Those deleted since, which any story may have held.
    gone: usize,
}

impl<'a> MadeParagraphs<'a> {
    fn read<T: ReadTxn>(txn: &T, by_key: &HashMap<&str, &'a Pilcrow>) -> Self {
        let mut made = Self {
            live: HashMap::new(),
            gone: 0,
        };
        for claim in claims(txn).into_values().flatten() {
            match (claim.origin, by_key.get(claim.owner.as_str())) {
                (ParagraphIdOrigin::Source | ParagraphIdOrigin::Persisted, _) => {}
                (_, Some(pilcrow)) => *made.live.entry(&pilcrow.story).or_default() += 1,
                (_, None) => made.gone += 1,
            }
        }
        made
    }

    fn at_most(&self, story: &str) -> usize {
        self.gone + self.live.get(story).copied().unwrap_or_default()
    }
}

fn claim<'a>(claims: &'a HashMap<u32, Vec<Claim>>, id: &str, owner: &str) -> Option<&'a Claim> {
    claims
        .get(&parse_paragraph_id(id)?)?
        .iter()
        .find(|claim| claim.owner == owner)
}

/// Claims `id` for `owner` and binds it to `pilcrow`.
fn attach(
    txn: &mut TransactionMut<'_>,
    pilcrow: &MapRef,
    owner: &str,
    id: &str,
    origin: ParagraphIdOrigin,
) {
    record_claim(txn, id, owner, origin, false);
    pilcrow.insert(txn, OOXML_PARA_ID, id);
}

fn source_assignments<T: ReadTxn>(txn: &T) -> HashMap<String, String> {
    txn.get_map(SOURCE_PARAGRAPH_IDS)
        .map(|map| {
            map.iter(txn)
                .filter_map(|(key, value)| match value {
                    Out::Any(Any::String(id)) if parse_paragraph_id(&id).is_some() => {
                        Some((key.to_owned(), id.to_string()))
                    }
                    _ => None,
                })
                .collect()
        })
        .unwrap_or_default()
}

fn record_claim(
    txn: &mut TransactionMut<'_>,
    id: &str,
    owner: &str,
    origin: ParagraphIdOrigin,
    published: bool,
) {
    txn.get_map(PARAGRAPH_IDS)
        .expect("paragraph IDs root is declared by EditingDoc::new")
        .insert(
            txn,
            format!("{id}/{owner}"),
            Any::Map(Arc::new(HashMap::from([
                ("origin".to_owned(), Any::from(origin.as_str())),
                ("published".to_owned(), Any::Bool(published)),
            ]))),
        );
}

/// Every Word paragraph ID and session key this replica has seen, whether
/// current, claimed, assigned or since deleted, and every pilcrow seeded as
/// editor-only. Built on first use and kept current by [`observe_seen`];
/// entries only accumulate, so a deleted identity stays reserved and a
/// promotion that undo reverts is found again.
#[derive(Default)]
pub(crate) struct Seen {
    ids: HashSet<u32>,
    keys: HashSet<String>,
    /// Pilcrows seeded as editor-only, with their stories.
    synthetic: Vec<(String, MapRef)>,
}

pub(crate) type SeenCell = Arc<Mutex<Option<Seen>>>;

/// The keys and Word paragraph IDs of a [`Seen`].
#[derive(Clone)]
pub(crate) struct SeenIds {
    ids: HashSet<u32>,
    keys: HashSet<String>,
}

impl EditingDoc {
    /// For betteroffice-agents, no promise.
    #[doc(hidden)]
    pub fn reserve_paragraph_ids(&self, issued: &BTreeSet<(String, Option<String>)>) {
        self.with_seen(&self.yrs_doc().transact(), |seen| {
            for (key, id) in issued {
                seen.keys.insert(key.clone());
                seen.ids.extend(id.as_deref().and_then(parse_paragraph_id));
            }
        });
    }

    pub(crate) fn checkpoint_seen_ids(&self, budget: usize) -> EditResult<Option<SeenIds>> {
        let seen = self.seen.lock().unwrap();
        let Some(seen) = seen.as_ref() else {
            return Ok(None);
        };
        let entries = seen
            .ids
            .len()
            .saturating_mul(size_of::<u32>())
            .saturating_add(seen.keys.len().saturating_mul(size_of::<String>()));
        let bytes = seen
            .keys
            .iter()
            .fold(entries, |bytes, key| bytes.saturating_add(key.len()));
        if bytes > budget {
            return Err(EditError::InvalidUpdate(format!(
                "checkpoint identities exceed {budget} bytes"
            )));
        }
        Ok(Some(seen.reserved()))
    }

    /// Reserves another replica's seen identities here too.
    pub(crate) fn reserve_seen(&self, seen: &SeenIds) {
        let txn = self.yrs_doc().transact();
        self.with_seen(&txn, |own| {
            own.ids.extend(&seen.ids);
            own.keys.extend(seen.keys.iter().cloned());
        });
    }
}

impl Seen {
    pub(crate) fn scan<T: ReadTxn>(txn: &T) -> Self {
        let mut seen = Self::default();
        for pilcrow in Scan::new(txn).pilcrows {
            seen.add(&pilcrow);
        }
        for (id, owners) in claims(txn) {
            seen.ids.insert(id);
            seen.keys
                .extend(owners.into_iter().map(|claim| claim.owner));
        }
        seen.ids.extend(
            source_assignments(txn)
                .values()
                .filter_map(|id| parse_paragraph_id(id)),
        );
        seen
    }

    /// Adds the keys and Word paragraph IDs another replica has seen.
    pub(crate) fn inherit(&mut self, other: &Self) {
        self.ids.extend(&other.ids);
        self.keys.extend(other.keys.iter().cloned());
    }

    fn reserved(&self) -> SeenIds {
        SeenIds {
            ids: self.ids.clone(),
            keys: self.keys.clone(),
        }
    }

    fn add(&mut self, pilcrow: &Pilcrow) {
        self.keys.insert(pilcrow.key.clone());
        for id in [&pilcrow.allocated, &pilcrow.source].into_iter().flatten() {
            self.ids.extend(parse_paragraph_id(id));
        }
        if pilcrow.synthetic && !self.synthetic.iter().any(|(_, map)| *map == pilcrow.map) {
            self.synthetic
                .push((pilcrow.story.clone(), pilcrow.map.clone()));
        }
    }

    fn add_story<T: ReadTxn>(&mut self, story: &str, text: &TextRef, txn: &T) {
        for diff in text.diff(txn, YChange::identity) {
            if let Out::YMap(map) = diff.insert
                && map_string(&map, txn, KIND_KEY).as_deref() == Some(crate::PILCROW_KIND)
            {
                self.add(&Pilcrow::read(story, map, txn));
            }
        }
    }
}

/// Keeps a replica's [`Seen`] identities current once they are first read:
/// stories as they are added, and every claim and assignment. A pilcrow
/// inserted into an existing story or re-keyed carries a copied identity or
/// one allocated, and so claimed, already.
pub(crate) fn observe_seen(doc: &Doc, cell: &SeenCell) -> Vec<Subscription> {
    let (stories, claimed, assigned) = {
        let txn = doc.transact();
        (
            txn.get_map(STORIES),
            txn.get_map(PARAGRAPH_IDS),
            txn.get_map(SOURCE_PARAGRAPH_IDS),
        )
    };
    let mut subscriptions = Vec::new();
    if let Some(stories) = stories {
        let cell = Arc::clone(cell);
        subscriptions.push(stories.observe(move |txn, event| {
            if let Some(seen) = cell.lock().unwrap().as_mut() {
                for (story, change) in event.keys(txn) {
                    if let EntryChange::Inserted(Out::YText(text))
                    | EntryChange::Updated(_, Out::YText(text)) = change
                    {
                        seen.add_story(story, text, txn);
                    }
                }
            }
        }));
    }
    if let Some(claimed) = claimed {
        let cell = Arc::clone(cell);
        subscriptions.push(claimed.observe(move |txn, event| {
            if let Some(seen) = cell.lock().unwrap().as_mut() {
                for key in event.keys(txn).keys() {
                    if let Some((id, owner)) = key.split_once('/') {
                        seen.ids.extend(parse_paragraph_id(id));
                        seen.keys.insert(owner.to_owned());
                    }
                }
            }
        }));
    }
    if let Some(assigned) = assigned {
        let cell = Arc::clone(cell);
        subscriptions.push(assigned.observe(move |txn, event| {
            if let Some(seen) = cell.lock().unwrap().as_mut() {
                for change in event.keys(txn).values() {
                    if let EntryChange::Inserted(Out::Any(Any::String(id)))
                    | EntryChange::Updated(_, Out::Any(Any::String(id))) = change
                    {
                        seen.ids.extend(parse_paragraph_id(id));
                    }
                }
            }
        }));
    }
    subscriptions
}

/// Allocates Word paragraph IDs and session keys that no current, reserved,
/// assigned or source identity uses.
pub(crate) struct IdAllocator {
    seen: SeenCell,
    source: Option<Arc<SourceIndex>>,
}

impl IdAllocator {
    pub(crate) fn new<T: ReadTxn>(doc: &EditingDoc, txn: &T) -> Self {
        doc.with_seen(txn, |_| ());
        Self {
            seen: doc.seen_cell(),
            source: doc.source_index(),
        }
    }

    fn allocate(&mut self, owner: &str) -> String {
        let mut guard = self.seen.lock().unwrap();
        let seen = guard
            .as_mut()
            .expect("IdAllocator::new builds the seen identities");
        let source = self.source.as_deref();
        let id = allocate_paragraph_id_where(owner, |id| {
            seen.ids.contains(&id) || source.is_some_and(|source| source.occupied.contains(&id))
        })
        .expect("the paragraph ID space outnumbers every document's paragraphs");
        seen.ids.insert(id);
        format_paragraph_id(id)
    }

    /// The next `clientId:counter` key no paragraph has carried.
    pub(crate) fn session_key<T: ReadTxn>(&mut self, doc: &EditingDoc, txn: &T) -> String {
        let mut guard = self.seen.lock().unwrap();
        let seen = guard
            .as_mut()
            .expect("IdAllocator::new builds the seen identities");
        loop {
            let key = doc.next_id(txn);
            if seen.keys.insert(key.clone()) {
                return key;
            }
        }
    }

    /// Allocates, claims and binds a fresh ID to `pilcrow`.
    pub(crate) fn bind(
        &mut self,
        txn: &mut TransactionMut<'_>,
        pilcrow: &MapRef,
        owner: &str,
        origin: ParagraphIdOrigin,
    ) -> String {
        let id = self.allocate(owner);
        attach(txn, pilcrow, owner, &id, origin);
        id
    }

    fn assign_source(
        &mut self,
        txn: &mut TransactionMut<'_>,
        owner: &str,
        origin: ParagraphIdOrigin,
    ) -> String {
        let id = self.allocate(owner);
        record_claim(txn, &id, owner, origin, false);
        txn.get_map(SOURCE_PARAGRAPH_IDS)
            .expect("source paragraph IDs root is declared by EditingDoc::new")
            .insert(txn, owner, id.as_str());
        id
    }
}

/// Makes an editor-only paragraph authored content in the mutation that
/// authors into it: it loses the synthetic marker and is allocated its own
/// Word paragraph ID.
pub(crate) fn promote(doc: &EditingDoc, txn: &mut TransactionMut<'_>, pilcrow: &MapRef) {
    if map_string(pilcrow, txn, PARA_ORIGIN).as_deref() != Some(SYNTHETIC) {
        return;
    }
    pilcrow.remove(txn, PARA_ORIGIN);
    let key = map_string(pilcrow, txn, PARA_ID).unwrap_or_default();
    IdAllocator::new(doc, txn).bind(txn, pilcrow, &key, ParagraphIdOrigin::Authored);
}

/// Takes the source ID off the mark of a story's last line that shows nothing, where the decision
/// on `change` took the line away. The mark has to stay and keeps its name, and accepted it reads
/// the same, so a save tells by this that what it does not show went with it; see [`LivingMarks`].
/// `change` has to be the one the file has on that mark, and nobody can have decided the rest of it
/// by itself: its numbers stand nowhere else in the file.
pub(crate) fn went(
    doc: &EditingDoc,
    txn: &mut TransactionMut<'_>,
    pilcrow: &MapRef,
    (deletion, change): (bool, Option<&Any>),
) {
    let taken = change.and_then(crate::queries::revision_parts);
    let source = doc.source_index();
    let source = source.filter(|source| !source.fields_in_changes);
    let id = map_string(pilcrow, txn, SOURCE_PARA_ID);
    let goes = source.zip(id).is_some_and(|(source, id)| {
        // After a split the mark carries the ID under the name of another line.
        let has = |seed: &Seeded| seed.source_para_id.as_ref() == Some(&id);
        let key = map_string(pilcrow, txn, PARA_ID);
        let key = key.filter(|key| source.seeded.get(key).is_some_and(has));
        let found = || source.seeded.iter().find(|(_, seed)| has(seed));
        let key = key.or_else(|| found().map(|(key, _)| key.clone()));
        let own = key.and_then(|key| source.view_of(&key));
        own.and_then(|(at, _)| source.mark_changes().get(&at))
            .is_some_and(|own| own.deletion == deletion && taken.as_ref() == Some(&own.stamp))
    });
    if goes {
        pilcrow.remove(txn, SOURCE_PARA_ID);
    }
}

/// [`promote`] for an edit at story unit `index`. Editor-only paragraphs are
/// empty and end their story, so only an edit at a story's final unit can
/// author into one; whether a seeded one still is editor-only is read from
/// its replicated marker.
pub(crate) fn promote_at(
    doc: &EditingDoc,
    txn: &mut TransactionMut<'_>,
    story_id: &str,
    story: &TextRef,
    index: u32,
) {
    if index + 1 == story.len(txn) {
        promote_story(doc, txn, story_id);
    }
}

pub(crate) fn would_promote_at<T: ReadTxn>(
    doc: &EditingDoc,
    txn: &T,
    story_id: &str,
    story: &TextRef,
    index: u32,
) -> bool {
    index.checked_add(1) == Some(story.len(txn))
        && doc.with_seen(txn, |seen| {
            seen.synthetic.iter().any(|(id, pilcrow)| {
                id == story_id
                    && map_string(pilcrow, txn, PARA_ORIGIN).as_deref() == Some(SYNTHETIC)
            })
        })
}

/// [`promote`] for an edit that authored into the paragraph ending `story_id`.
pub(crate) fn promote_story(doc: &EditingDoc, txn: &mut TransactionMut<'_>, story_id: &str) {
    let seeded: Vec<MapRef> = doc.with_seen(&*txn, |seen| {
        seen.synthetic
            .iter()
            .filter(|(story, _)| story == story_id)
            .map(|(_, pilcrow)| pilcrow.clone())
            .collect()
    });
    for pilcrow in seeded {
        promote(doc, txn, &pilcrow);
    }
}

/// How a claimant holds the ID it shares with others.
#[derive(Clone, Copy, Debug, Eq, Ord, PartialEq, PartialOrd)]
enum Standing {
    /// Neither the seeded paragraph nor holding its own claim: a copy.
    Unowned,
    /// An unsaved claim no paragraph holds any more: it keeps its ID from copies.
    Reserved,
    /// Claimed by its own key, not yet saved.
    Unpublished,
    Published,
    /// Recorded from the source package.
    Source,
}

#[derive(Clone, Copy, Debug, Eq, PartialEq)]
enum Holder {
    Pilcrow(usize),
    Occurrence(usize, u32),
    /// A source ID or claim no paragraph holds any more: it stays reserved.
    Retired,
}

struct Claimant {
    holder: Holder,
    id: u32,
    text: String,
    owner: String,
    standing: Standing,
    /// Other stories' views of the holder's source paragraph, sharing its ID.
    views: Vec<usize>,
}

fn claim_standing(claims: &HashMap<u32, Vec<Claim>>, id: &str, owner: &str) -> Standing {
    match claim(claims, id, owner) {
        Some(claim) if claim.published => Standing::Published,
        Some(_) => Standing::Unpublished,
        None => Standing::Unowned,
    }
}

/// How a pilcrow holds the ID it saves with under its own key.
fn pilcrow_standing(
    pilcrow: &Pilcrow,
    source: Option<&SourceIndex>,
    claims: &HashMap<u32, Vec<Claim>>,
) -> Standing {
    let Some((text, from_source)) = pilcrow.saved_id(source) else {
        return Standing::Unowned;
    };
    match (from_source, source) {
        (true, Some(source)) => match parse_paragraph_id(&text) {
            Some(id) if source.seeds(&pilcrow.key, id) => Standing::Source,
            _ => Standing::Unowned,
        },
        (true, None) => Standing::Source,
        (false, _) => claim_standing(claims, &text, &pilcrow.key),
    }
}

/// Groups the holders of each shared ID in package order: seeded paragraphs
/// and source occurrences by part and ordinal, then other paragraphs by story,
/// then the source IDs and claims no paragraph holds any more, which stay
/// reserved. Views of one source paragraph in stories sharing its part
/// are one holder. A `copies` pilcrow holds no identity it carries, and a
/// `renamed` one gives up its key. Only groups a live holder shares are
/// returned.
fn collisions(
    scan: &Scan,
    source: Option<&SourceIndex>,
    claims: &HashMap<u32, Vec<Claim>>,
    assignments: &HashMap<String, String>,
    copies: &HashSet<usize>,
    renamed: &HashMap<usize, &str>,
) -> Vec<Vec<Claimant>> {
    let mut ordered: Vec<((usize, u32, usize), Claimant)> = Vec::new();
    let mut live: HashSet<(String, u32)> = HashSet::new();
    let mut viewed: HashMap<((usize, u32), u32), (usize, usize)> = HashMap::new();
    for (index, pilcrow) in scan.pilcrows.iter().enumerate() {
        let Some((text, _)) = pilcrow.saved_id(source) else {
            continue;
        };
        let Some(id) = parse_paragraph_id(&text) else {
            continue;
        };
        let copy = copies.contains(&index);
        let rename = renamed.get(&index).copied();
        let standing = if copy || rename.is_some() {
            Standing::Unowned
        } else {
            pilcrow_standing(pilcrow, source, claims)
        };
        let view = source
            .filter(|_| !copy && rename.is_none())
            .and_then(|source| Some((source, source.view_of(&pilcrow.key)?)));
        if !copy {
            live.insert((pilcrow.key.clone(), id));
        }
        if let Some((source, ((part, ordinal), rank))) = view {
            for key in &source.parts[part].backed[&ordinal] {
                live.insert((key.clone(), id));
            }
            if let Some(&(best, at)) = viewed.get(&((part, ordinal), id)) {
                let claimant = &mut ordered[at].1;
                claimant.standing = claimant.standing.max(standing);
                if rank < best {
                    if let Holder::Pilcrow(previous) = claimant.holder {
                        claimant.views.push(previous);
                    }
                    claimant.holder = Holder::Pilcrow(index);
                    claimant.owner = pilcrow.key.clone();
                    viewed.insert(((part, ordinal), id), (rank, at));
                } else {
                    claimant.views.push(index);
                }
                continue;
            }
            viewed.insert(((part, ordinal), id), (rank, ordered.len()));
        }
        let order = match view {
            Some((_, ((part, ordinal), _))) => (part, ordinal, 0),
            None => (usize::MAX, 0, index),
        };
        ordered.push((
            order,
            Claimant {
                holder: Holder::Pilcrow(index),
                id,
                text,
                owner: rename.unwrap_or(&pilcrow.key).to_owned(),
                standing,
                views: Vec::new(),
            },
        ));
    }
    if let Some(source) = source {
        for (part_index, occurrence) in source.unbacked() {
            let part = &source.parts[part_index];
            let owner = occurrence_owner(part, occurrence.ordinal);
            let (text, standing) = match assignments.get(&owner) {
                Some(id) => (id.clone(), claim_standing(claims, id, &owner)),
                None => match valid(occurrence.para_id.clone()) {
                    Some(id) => (id, Standing::Source),
                    None => continue,
                },
            };
            let Some(id) = parse_paragraph_id(&text) else {
                continue;
            };
            live.insert((owner.clone(), id));
            ordered.push((
                (part_index, occurrence.ordinal, 0),
                Claimant {
                    holder: Holder::Occurrence(part_index, occurrence.ordinal),
                    id,
                    text,
                    owner,
                    standing,
                    views: Vec::new(),
                },
            ));
        }
    }
    let mut retired = Vec::new();
    let mut retire = |id: u32, owner: &str, standing: Standing| {
        if !live.contains(&(owner.to_owned(), id)) {
            retired.push((
                (usize::MAX, u32::MAX, usize::MAX),
                Claimant {
                    holder: Holder::Retired,
                    id,
                    text: format_paragraph_id(id),
                    owner: owner.to_owned(),
                    standing,
                    views: Vec::new(),
                },
            ));
        }
    };
    for (id, owners) in claims {
        for claim in owners {
            let standing = if claim.published {
                Standing::Published
            } else {
                Standing::Reserved
            };
            retire(*id, &claim.owner, standing);
        }
    }
    if let Some(source) = source {
        for (key, seed) in &source.seeded {
            if let Some(id) = seed.source_para_id.as_deref().and_then(parse_paragraph_id) {
                retire(id, key, Standing::Source);
            }
        }
    }
    crate::sort::sort_by(&mut retired, &|left, right| {
        (left.1.id, &left.1.owner).cmp(&(right.1.id, &right.1.owner))
    });
    crate::sort::sort_by_key(&mut ordered, &|(order, _)| *order);
    ordered.extend(retired);
    let mut groups: BTreeMap<u32, Vec<Claimant>> = BTreeMap::new();
    for (_, claimant) in ordered {
        groups.entry(claimant.id).or_default().push(claimant);
    }
    groups
        .into_values()
        .filter(|group| {
            group.len() > 1
                && group
                    .iter()
                    .any(|claimant| claimant.holder != Holder::Retired)
        })
        .collect()
}

/// Which claimants of one ID take new IDs, and whether saved claims conflict.
/// Every claimant below the strongest standing loses. Among the strongest,
/// source duplicates are repaired only when `persist` asks, the first in
/// package order keeping the ID; unpublished claims and copies keep it for
/// the smallest owner; reserved and published claims all keep it, and
/// published ones conflict.
fn losers(group: &[Claimant], persist: bool) -> (Vec<usize>, bool) {
    let best = group
        .iter()
        .map(|claimant| claimant.standing)
        .max()
        .unwrap_or(Standing::Unowned);
    let top: Vec<usize> = (0..group.len())
        .filter(|index| group[*index].standing == best)
        .collect();
    let mut losers: Vec<usize> = (0..group.len())
        .filter(|index| group[*index].standing != best)
        .collect();
    let keeper = match best {
        Standing::Source if persist => Some(top[0]),
        Standing::Unpublished | Standing::Unowned => top
            .iter()
            .copied()
            .min_by(|left, right| group[*left].owner.cmp(&group[*right].owner)),
        Standing::Reserved | Standing::Published | Standing::Source => None,
    };
    if let Some(keeper) = keeper {
        losers.extend(top.iter().copied().filter(|index| *index != keeper));
    }
    losers.sort_unstable();
    (losers, best == Standing::Published && top.len() > 1)
}

/// Flags identity-relevant changes while an update integrates.
pub(crate) struct IdentityWatch {
    changed: Arc<AtomicBool>,
    _subscriptions: Vec<Subscription>,
}

impl IdentityWatch {
    pub(crate) fn new(doc: &Doc) -> Self {
        let changed = Arc::new(AtomicBool::new(false));
        let txn = doc.transact();
        let (stories, assignments) = (txn.get_map(STORIES), txn.get_map(SOURCE_PARAGRAPH_IDS));
        drop(txn);
        let mut subscriptions = Vec::new();
        if let Some(stories) = stories {
            let flag = Arc::clone(&changed);
            subscriptions.push(stories.observe_deep(move |txn, events| {
                let relevant = events.iter().any(|event| match event {
                    Event::Map(event) => event.keys(txn).iter().any(|(key, change)| {
                        matches!(key.as_ref(), PARA_ID | OOXML_PARA_ID | SOURCE_PARA_ID)
                            || matches!(change, EntryChange::Inserted(Out::YText(_)))
                    }),
                    Event::Text(event) => event
                        .delta(txn)
                        .iter()
                        .any(|delta| matches!(delta, Delta::Inserted(Out::YMap(_), _))),
                    _ => false,
                });
                if relevant {
                    flag.store(true, Ordering::Relaxed);
                }
            }));
        }
        if let Some(assignments) = assignments {
            let flag = Arc::clone(&changed);
            subscriptions.push(assignments.observe(move |_, _| {
                flag.store(true, Ordering::Relaxed);
            }));
        }
        Self {
            changed,
            _subscriptions: subscriptions,
        }
    }

    pub(crate) fn changed(&self) -> bool {
        self.changed.load(Ordering::Relaxed)
    }
}

struct Reassignment {
    holder: Holder,
    previous: String,
    /// The pilcrow carries a source ID that is not its own: a copy's.
    copied_source: bool,
    /// Other stories' views of the holder, which take its new ID too.
    views: Vec<usize>,
}

struct Repairs {
    /// `(pilcrow, previous key, new key)`.
    renamed: Vec<(usize, String, String)>,
    reassigned: Vec<Reassignment>,
    conflicts: Vec<(String, Vec<Holder>)>,
}

impl Repairs {
    fn is_empty(&self) -> bool {
        self.renamed.is_empty() && self.reassigned.is_empty()
    }
}

pub(crate) struct IdentityRepair {
    source: Arc<Mutex<Option<SourcePackage>>>,
    seen: SeenCell,
}

impl IdentityRepair {
    fn source_index(&self) -> Option<Arc<SourceIndex>> {
        source_index(&self.source)
    }

    fn with_seen<T: ReadTxn, R>(&self, txn: &T, f: impl FnOnce(&mut Seen) -> R) -> R {
        let mut seen = self.seen.lock().unwrap();
        f(seen.get_or_insert_with(|| Seen::scan(txn)))
    }

    pub(crate) fn repair(&self, txn: &mut TransactionMut<'_>) -> Vec<String> {
        let (scan, plan) = self.plan_repairs(&*txn, false, &|_| false);
        if plan.is_empty() {
            return Vec::new();
        }
        self.with_seen(&*txn, |_| ());
        let mut allocator = IdAllocator {
            seen: Arc::clone(&self.seen),
            source: self.source_index(),
        };
        let mut stories: BTreeSet<String> = plan
            .renamed
            .iter()
            .map(|(index, _, _)| scan.pilcrows[*index].story.clone())
            .collect();
        for assignment in EditingDoc::apply_repairs(txn, &scan, &mut allocator, &plan) {
            if let ParagraphRef::Session { story, .. } = assignment.paragraph {
                stories.insert(story);
            }
        }
        stories.into_iter().collect()
    }
}

impl EditingDoc {
    /// [`Scan::new`] over the committed state `txn` reads, shared by every
    /// read-only query until the next committed change.
    fn committed_scan(&self, txn: &Transaction<'_>) -> Arc<Scan> {
        // No commit lands while `txn` is open, so this is the epoch of what it reads.
        let epoch = self.epoch.load(Ordering::Relaxed);
        let mut cache = self.scan_cache.0.lock().unwrap();
        if let Some((cached, scan)) = cache.as_ref()
            && *cached == epoch
        {
            return Arc::clone(scan);
        }
        let scan = Arc::new(Scan::new(txn));
        *cache = Some((epoch, Arc::clone(&scan)));
        scan
    }

    /// Starts a new opening of this document: writes its generation into
    /// replicated state, identical on every replica that syncs it, so session
    /// anchors are scoped to that opening. Every path that establishes a document
    /// session calls it; `generation` fixes the value, as a deterministic
    /// shared seed needs, and is otherwise freshly minted. System-origin and
    /// outside undo.
    ///
    /// On bare Wasm, fresh instances can share session IDs and version tokens for identical packages or openings without a retained source package (unsourced documents, previews, peer bootstraps).
    pub fn begin_opening(&self, generation: Option<&str>) {
        self.clear_edit_provenance();
        self.save_story_states.lock().unwrap().clear();
        *self.saved_revision_ids.lock().unwrap() = Default::default();
        self.projection.lock().unwrap().reset_opening();
        let generation = generation.map_or_else(|| fresh_generation(self), str::to_owned);
        let mut txn = self.transact_for(&EditCtx::system(""));
        let session = txn
            .get_map(SESSION)
            .expect("session root is declared by EditingDoc::new");
        session.insert(&mut txn, GENERATION, generation);
        // Behind all else an opening writes: a version that does not know the entry ends one short.
        // Beside the text of another session the entry is theirs to leave.
        let own = crate::story_text(&txn, "body").is_some_and(|body| {
            let client = self.yrs_doc().client_id();
            matches!(AsRef::<Branch>::as_ref(&body).id(), BranchID::Nested(id) if id.client == client)
        });
        let filled = self.source_metadata().filter(|_| own);
        let filled = filled
            .as_ref()
            .and_then(|source| source.field_source.as_ref());
        if let Some((entry, _)) = filled {
            if crate::map_string(&session, &txn, FIELD_SOURCE).as_ref() != Some(entry) {
                session.insert(&mut txn, FIELD_SOURCE, entry.as_str());
            }
        }
    }

    #[cfg(any(
        test,
        all(
            target_family = "wasm",
            target_os = "unknown",
            not(all(feature = "wasm", target_arch = "wasm32"))
        )
    ))]
    pub(crate) fn opening_package_hash(&self) -> u64 {
        match self.source.lock().unwrap().as_ref() {
            Some(SourcePackage::Ready(index)) => digest_prefix(index.package_digest()),
            Some(SourcePackage::Pending(bytes, digest)) => digest.as_deref().map_or_else(
                || digest_prefix(&crate::seed::package_digest(bytes)),
                digest_prefix,
            ),
            None => 0,
        }
    }

    /// Whether an opening has written this document's generation.
    pub(crate) fn has_opening(&self) -> bool {
        let txn = self.yrs_doc().transact();
        txn.get_map(SESSION)
            .is_some_and(|session| session.contains_key(&txn, GENERATION))
    }

    /// The collaborative document session: the opening generation (see
    /// [`Self::begin_opening`]) and the CRDT identity of the body story. Both
    /// are replicated, so every replica of one opening shares it, and a fresh
    /// opening or a replaced body is a new session.
    pub fn session_id(&self) -> String {
        let txn = self.yrs_doc().transact();
        let generation = txn
            .get_map(SESSION)
            .and_then(|session| map_string(&session, &txn, GENERATION));
        let story = txn.get_map(STORIES).and_then(|stories| {
            story_ref(&txn, "body").ok().map(Out::YText).or_else(|| {
                let mut names: Vec<String> = crate::live_stories(&stories, &txn)
                    .map(|(id, _)| id.to_owned())
                    .collect();
                crate::sort::sort(&mut names);
                names.first().and_then(|name| stories.get(&txn, name))
            })
        });
        let story = match story {
            Some(Out::YText(text)) => match AsRef::<Branch>::as_ref(&text).id() {
                BranchID::Nested(id) => format!("{}.{}", id.client, id.clock),
                BranchID::Root(name) => name.to_string(),
            },
            _ => String::new(),
        };
        match generation {
            Some(generation) => format!("{generation}.{story}"),
            None => story,
        }
    }

    pub(crate) fn identity_repair(&self) -> IdentityRepair {
        IdentityRepair {
            source: Arc::clone(&self.source),
            seen: self.seen_cell(),
        }
    }

    fn plan_repairs<T: ReadTxn>(
        &self,
        txn: &T,
        persist: bool,
        copy: &dyn Fn(&MapRef) -> bool,
    ) -> (Scan, Repairs) {
        self.identity_repair().plan_repairs(txn, persist, copy)
    }
}

impl IdentityRepair {
    /// Plans the repairs of duplicated identities. A pilcrow `copy` accepts
    /// holds none of the identity it carries: it never keeps a duplicate, nor
    /// a key or ID a paragraph since deleted held, whatever key it names.
    fn plan_repairs<T: ReadTxn>(
        &self,
        txn: &T,
        persist: bool,
        copy: &dyn Fn(&MapRef) -> bool,
    ) -> (Scan, Repairs) {
        let source = self.source_index();
        let scan = Scan::new(txn);
        let claims = claims(txn);
        let copies: HashSet<usize> = (0..scan.pilcrows.len())
            .filter(|index| copy(&scan.pilcrows[*index].map))
            .collect();
        let standing = |index: usize| {
            if copies.contains(&index) {
                Standing::Unowned
            } else {
                pilcrow_standing(&scan.pilcrows[index], source.as_deref(), &claims)
            }
        };
        let claimed: HashSet<&str> = claims
            .values()
            .flatten()
            .map(|claim| claim.owner.as_str())
            .collect();
        let reserved = |key: &str| {
            claimed.contains(key)
                || source
                    .as_deref()
                    .is_some_and(|source| source.seeded.contains_key(key))
                || self.with_seen(txn, |seen| seen.keys.contains(key))
        };
        let mut holders: BTreeMap<&str, Vec<usize>> = BTreeMap::new();
        for (index, pilcrow) in scan.pilcrows.iter().enumerate() {
            holders.entry(pilcrow.key.as_str()).or_default().push(index);
        }
        let mut renamed = Vec::new();
        let mut repaired_keys = HashSet::new();
        for (key, indexes) in &holders {
            if !key.is_empty() && indexes.len() == 1 && !copies.contains(&indexes[0]) {
                continue;
            }
            let keeper = indexes
                .iter()
                .copied()
                .filter(|index| !key.is_empty() && (!copies.contains(index) || !reserved(key)))
                .max_by_key(|index| {
                    (
                        !copies.contains(index),
                        standing(*index),
                        std::cmp::Reverse(*index),
                    )
                });
            for index in indexes
                .iter()
                .copied()
                .filter(|index| Some(*index) != keeper)
            {
                let pilcrow = &scan.pilcrows[index];
                let base = derived_key(&pilcrow.map);
                let mut key = base.clone();
                let mut suffix = 0u64;
                while holders.contains_key(key.as_str())
                    || claimed.contains(key.as_str())
                    || !repaired_keys.insert(key.clone())
                {
                    suffix += 1;
                    key = format!("{base}~{suffix}");
                }
                renamed.push((index, pilcrow.key.clone(), key));
            }
        }
        crate::sort::sort_by_key(&mut renamed, &|(index, _, _)| *index);
        let renamed_keys: HashMap<usize, &str> = renamed
            .iter()
            .map(|(index, _, key)| (*index, key.as_str()))
            .collect();
        let mut repairs = Repairs {
            renamed: Vec::new(),
            reassigned: Vec::new(),
            conflicts: Vec::new(),
        };
        let groups = collisions(
            &scan,
            source.as_deref(),
            &claims,
            &source_assignments(txn),
            &copies,
            &renamed_keys,
        );
        for group in groups {
            let (losers, conflict) = losers(&group, persist);
            let saved_live = group.iter().any(|claimant| {
                claimant.standing == Standing::Published && claimant.holder != Holder::Retired
            });
            if conflict && saved_live {
                repairs.conflicts.push((
                    format_paragraph_id(group[0].id),
                    group
                        .iter()
                        .filter(|claimant| claimant.standing == Standing::Published)
                        .map(|claimant| claimant.holder)
                        .collect(),
                ));
            }
            for loser in losers {
                let claimant = &group[loser];
                if claimant.holder == Holder::Retired {
                    continue;
                }
                let copied_source = match claimant.holder {
                    Holder::Pilcrow(index) => {
                        let pilcrow = &scan.pilcrows[index];
                        pilcrow.source.is_some()
                            && (renamed_keys.contains_key(&index)
                                || copies.contains(&index)
                                || source.as_deref().is_some_and(|source| {
                                    !source.seeded.contains_key(&pilcrow.key)
                                }))
                    }
                    Holder::Occurrence(..) | Holder::Retired => false,
                };
                repairs.reassigned.push(Reassignment {
                    holder: claimant.holder,
                    previous: claimant.text.clone(),
                    copied_source,
                    views: claimant.views.clone(),
                });
            }
        }
        repairs.renamed = renamed;
        (scan, repairs)
    }
}

impl EditingDoc {
    /// Deterministically restores unique session keys and Word paragraph IDs
    /// after divergent replicas merged; see [`Self::persist_paragraph_ids`]
    /// for the ownership rules. Duplicated source IDs and conflicting saved
    /// claims are left for an explicit persistence. Writes nothing when
    /// nothing collides. Returns the `(previous, new)` session keys.
    pub(crate) fn repair_paragraph_identities(&self) -> Vec<(ParagraphId, ParagraphId)> {
        let (_, plan) = self.plan_repairs(&self.yrs_doc().transact(), false, &|_| false);
        if plan.is_empty() {
            return Vec::new();
        }
        let mut txn = self.transact_for(&EditCtx::system(""));
        let (scan, plan) = self.plan_repairs(&txn, false, &|_| false);
        let mut allocator = IdAllocator::new(self, &txn);
        Self::apply_repairs(&mut txn, &scan, &mut allocator, &plan);
        plan.renamed
            .into_iter()
            .map(|(_, previous, key)| (previous, key))
            .collect()
    }

    /// Repairs, within the transaction that made them, the duplicates that
    /// raw ops introduced: a pilcrow they inserted (created by this replica
    /// from clock `since` on) or re-keyed is the copy, and the paragraph it
    /// copied keeps its identity. The identity each copy ends with is then
    /// its own: its ID is claimed for its key, so a save publishes it and a
    /// deletion leaves it reserved, and its key is never allocated again.
    pub(crate) fn repair_copies(
        &self,
        txn: &mut TransactionMut<'_>,
        since: u32,
        rekeyed: &[MapRef],
    ) {
        let client = yrs::ClientID::new(self.client_id());
        let copy = |map: &MapRef| {
            rekeyed.contains(map)
                || matches!(
                    AsRef::<Branch>::as_ref(map).id(),
                    BranchID::Nested(id) if id.client == client && id.clock >= since
                )
        };
        let (scan, plan) = self.plan_repairs(&*txn, false, &copy);
        if !plan.is_empty() {
            let mut allocator = IdAllocator::new(self, &*txn);
            Self::apply_repairs(txn, &scan, &mut allocator, &plan);
        }
        let keys: HashMap<usize, &str> = plan
            .renamed
            .iter()
            .map(|(index, _, key)| (*index, key.as_str()))
            .collect();
        let reassigned: HashSet<usize> = plan
            .reassigned
            .iter()
            .filter_map(|reassignment| match reassignment.holder {
                Holder::Pilcrow(index) => Some(index),
                Holder::Occurrence(..) | Holder::Retired => None,
            })
            .collect();
        let claims = claims(&*txn);
        for (index, pilcrow) in scan.pilcrows.iter().enumerate() {
            if !copy(&pilcrow.map) {
                continue;
            }
            let key = keys.get(&index).copied().unwrap_or(&pilcrow.key);
            self.with_seen(&*txn, |seen| seen.keys.insert(key.to_owned()));
            let id = pilcrow.allocated.as_deref().and_then(parse_paragraph_id);
            if let Some(id) = id.filter(|_| !reassigned.contains(&index))
                && claim(&claims, &format_paragraph_id(id), key).is_none()
            {
                record_claim(
                    txn,
                    &format_paragraph_id(id),
                    key,
                    ParagraphIdOrigin::Authored,
                    false,
                );
            }
        }
    }

    fn source_story_of(
        scan: &Scan,
        source: Option<&SourceIndex>,
        holder: Holder,
    ) -> Option<SourceStory> {
        let source = source?;
        match holder {
            Holder::Pilcrow(index) => source
                .roots
                .get(scan.root(&scan.pilcrows[index].story))
                .cloned(),
            Holder::Occurrence(part, ordinal) => {
                let part = &source.parts[part];
                Some(part.story(part.occurrence(ordinal)?.item_id.as_deref()))
            }
            Holder::Retired => None,
        }
    }

    fn apply_repairs(
        txn: &mut TransactionMut<'_>,
        scan: &Scan,
        allocator: &mut IdAllocator,
        plan: &Repairs,
    ) -> Vec<ParagraphIdAssignment> {
        let source = allocator.source.clone();
        let mut keys: BTreeMap<usize, (&str, &str)> = BTreeMap::new();
        for (index, previous, key) in &plan.renamed {
            scan.pilcrows[*index].map.insert(txn, PARA_ID, key.as_str());
            keys.insert(*index, (previous.as_str(), key.as_str()));
        }
        let mut assignments = Vec::new();
        for reassignment in &plan.reassigned {
            let source_story = Self::source_story_of(scan, source.as_deref(), reassignment.holder);
            match reassignment.holder {
                Holder::Pilcrow(index) => {
                    let pilcrow = &scan.pilcrows[index];
                    if reassignment.copied_source {
                        pilcrow.map.remove(txn, SOURCE_PARA_ID);
                    }
                    let (replaced, key) = match keys.remove(&index) {
                        Some((previous, key)) => (Some(previous.to_owned()), key.to_owned()),
                        None => (None, pilcrow.key.clone()),
                    };
                    let id = allocator.bind(txn, &pilcrow.map, &key, ParagraphIdOrigin::Repaired);
                    assignments.push(ParagraphIdAssignment {
                        paragraph: ParagraphRef::Session {
                            story: pilcrow.story.clone(),
                            para_id: key,
                        },
                        replaced_para_id: replaced,
                        previous_ooxml_para_id: Some(reassignment.previous.clone()),
                        ooxml_para_id: id.clone(),
                        origin: ParagraphIdOrigin::Repaired,
                        source_story: source_story.clone(),
                    });
                    for view in &reassignment.views {
                        let view = &scan.pilcrows[*view];
                        attach(txn, &view.map, &view.key, &id, ParagraphIdOrigin::Repaired);
                        assignments.push(ParagraphIdAssignment {
                            paragraph: view.session_ref(),
                            replaced_para_id: None,
                            previous_ooxml_para_id: Some(reassignment.previous.clone()),
                            ooxml_para_id: id.clone(),
                            origin: ParagraphIdOrigin::Repaired,
                            source_story: source_story.clone(),
                        });
                    }
                }
                Holder::Retired => {}
                Holder::Occurrence(part, ordinal) => {
                    let Some(source) = source.as_deref() else {
                        continue;
                    };
                    let part = &source.parts[part];
                    let id = allocator.assign_source(
                        txn,
                        &occurrence_owner(part, ordinal),
                        ParagraphIdOrigin::Repaired,
                    );
                    assignments.push(ParagraphIdAssignment {
                        paragraph: ParagraphRef::Source(source.reference(part, ordinal)),
                        replaced_para_id: None,
                        previous_ooxml_para_id: Some(reassignment.previous.clone()),
                        ooxml_para_id: id,
                        origin: ParagraphIdOrigin::Repaired,
                        source_story,
                    });
                }
            }
        }
        for (index, (previous, key)) in keys {
            let pilcrow = &scan.pilcrows[index];
            if let Some((id, _)) = pilcrow.saved_id(source.as_deref()) {
                assignments.push(ParagraphIdAssignment {
                    paragraph: ParagraphRef::Session {
                        story: pilcrow.story.clone(),
                        para_id: key.to_owned(),
                    },
                    replaced_para_id: Some(previous.to_owned()),
                    previous_ooxml_para_id: None,
                    ooxml_para_id: id,
                    origin: ParagraphIdOrigin::Repaired,
                    source_story: Self::source_story_of(
                        scan,
                        source.as_deref(),
                        Holder::Pilcrow(index),
                    ),
                });
            }
        }
        assignments
    }

    /// Gives every paragraph that saves without a Word paragraph ID a fresh
    /// one, across the session stories and the retained package's source
    /// paragraphs outside them; an editor-only paragraph gets one only once
    /// it holds content. Repairs duplicates by ownership: source IDs and
    /// saved claims keep their IDs over unsaved claims and copies, and the
    /// first occurrence in package order keeps a duplicated source ID. Saved
    /// claims that conflict stay and are reported. A refusal leaves the
    /// document unchanged. The change is replicated, system-origin and
    /// outside undo, and later saves keep it.
    pub fn persist_paragraph_ids(&self) -> Result<PersistedParagraphIds, ParagraphIdRefusal> {
        let source = self.source_index();
        let mut txn = self.transact_for(&EditCtx::system(""));
        let (scan, plan) = self.plan_repairs(&txn, true, &|_| false);
        if let Some(source) = source.as_deref() {
            for reassignment in &plan.reassigned {
                let Holder::Occurrence(part, _) = reassignment.holder else {
                    continue;
                };
                let part = &source.parts[part];
                let previous = parse_paragraph_id(&reassignment.previous);
                if part.kind != SourceStoryKind::Comment
                    || !previous.is_some_and(|id| source.comment_references.contains(&id))
                {
                    continue;
                }
                let holders: Vec<&ParagraphOccurrence> = part
                    .occurrences
                    .iter()
                    .filter(|occurrence| {
                        occurrence.para_id.as_deref().and_then(parse_paragraph_id) == previous
                    })
                    .collect();
                if holders.len() > 1 {
                    let mut comment_ids: Vec<String> = holders
                        .iter()
                        .filter_map(|occurrence| occurrence.item_id.clone())
                        .collect();
                    comment_ids.dedup();
                    return Err(ParagraphIdRefusal::AmbiguousCommentReference {
                        ooxml_para_id: reassignment.previous.clone(),
                        comment_ids,
                    });
                }
            }
        }
        let mut allocator = IdAllocator::new(self, &txn);
        let mut report = PersistedParagraphIds {
            assignments: Self::apply_repairs(&mut txn, &scan, &mut allocator, &plan),
            diagnostics: Vec::new(),
        };
        for (id, holders) in &plan.conflicts {
            report
                .diagnostics
                .push(ParagraphIdDiagnostic::ConflictingSavedIds {
                    ooxml_para_id: id.clone(),
                    paragraphs: holders
                        .iter()
                        .filter_map(|holder| holder_ref(&scan, source.as_deref(), *holder))
                        .collect(),
                });
        }
        let handled: HashSet<usize> = plan
            .reassigned
            .iter()
            .filter_map(|reassignment| match reassignment.holder {
                Holder::Pilcrow(index) => Some(index),
                Holder::Occurrence(..) | Holder::Retired => None,
            })
            .chain(plan.renamed.iter().map(|(index, _, _)| *index))
            .collect();
        let mut shared: HashMap<(usize, u32), String> = HashMap::new();
        for (index, pilcrow) in scan.pilcrows.iter().enumerate() {
            if (pilcrow.synthetic && !pilcrow.content)
                || handled.contains(&index)
                || pilcrow.saved_id(source.as_deref()).is_some()
            {
                continue;
            }
            if pilcrow.synthetic {
                pilcrow.map.remove(&mut txn, PARA_ORIGIN);
            }
            let occurrence = source
                .as_deref()
                .and_then(|source| source.view_of(&pilcrow.key))
                .map(|(occurrence, _)| occurrence);
            let id = match occurrence.and_then(|occurrence| shared.get(&occurrence)) {
                Some(id) => {
                    attach(
                        &mut txn,
                        &pilcrow.map,
                        &pilcrow.key,
                        id,
                        ParagraphIdOrigin::Persisted,
                    );
                    id.clone()
                }
                None => allocator.bind(
                    &mut txn,
                    &pilcrow.map,
                    &pilcrow.key,
                    ParagraphIdOrigin::Persisted,
                ),
            };
            if let Some(occurrence) = occurrence {
                shared.entry(occurrence).or_insert_with(|| id.clone());
            }
            report.assignments.push(ParagraphIdAssignment {
                paragraph: pilcrow.session_ref(),
                replaced_para_id: None,
                previous_ooxml_para_id: None,
                ooxml_para_id: id,
                origin: ParagraphIdOrigin::Persisted,
                source_story: Self::source_story_of(
                    &scan,
                    source.as_deref(),
                    Holder::Pilcrow(index),
                ),
            });
        }
        match source.as_deref() {
            Some(source) => {
                let assigned = source_assignments(&txn);
                for (part_index, occurrence) in source.unbacked() {
                    let part = &source.parts[part_index];
                    let owner = occurrence_owner(part, occurrence.ordinal);
                    if assigned.contains_key(&owner) || valid(occurrence.para_id.clone()).is_some()
                    {
                        continue;
                    }
                    let id =
                        allocator.assign_source(&mut txn, &owner, ParagraphIdOrigin::Persisted);
                    report.assignments.push(ParagraphIdAssignment {
                        paragraph: ParagraphRef::Source(source.reference(part, occurrence.ordinal)),
                        replaced_para_id: None,
                        previous_ooxml_para_id: None,
                        ooxml_para_id: id,
                        origin: ParagraphIdOrigin::Persisted,
                        source_story: Some(part.story(occurrence.item_id.as_deref())),
                    });
                }
            }
            None => report
                .diagnostics
                .push(ParagraphIdDiagnostic::NoSourcePackage),
        }
        Ok(report)
    }

    /// Reconciles what a save wrote with the live state and publishes it:
    /// `saved` holds the `(owner, ID)` pairs the save captured, an owner being
    /// a session key or a source occurrence's `{partUri}#{ordinal}`. A pair
    /// whose owner now saves with another ID, or whose ID another paragraph
    /// took since the capture, is stale: it is returned and not published.
    /// The rest are marked published, so they keep their IDs against unsaved
    /// claims from other replicas. Writes nothing when nothing changes.
    pub fn record_saved_paragraph_ids(&self, saved: &[(String, String)]) -> Vec<(String, String)> {
        let source = self.source_index();
        let (stale, unpublished) = {
            let txn = self.yrs_doc().transact();
            let claims = claims(&txn);
            let assignments = source_assignments(&txn);
            let mut current: HashMap<String, u32> = HashMap::new();
            for pilcrow in &self.committed_scan(&txn).pilcrows {
                if let Some(id) = pilcrow
                    .saved_id(source.as_deref())
                    .and_then(|(id, _)| parse_paragraph_id(&id))
                {
                    current.insert(pilcrow.key.clone(), id);
                }
            }
            if let Some(source) = source.as_deref() {
                for (part_index, occurrence) in source.unbacked() {
                    let owner = occurrence_owner(&source.parts[part_index], occurrence.ordinal);
                    let id = assignments
                        .get(&owner)
                        .cloned()
                        .or_else(|| valid(occurrence.para_id.clone()));
                    if let Some(id) = id.as_deref().and_then(parse_paragraph_id) {
                        current.insert(owner, id);
                    }
                }
            }
            let mut by_id: HashMap<u32, Vec<&str>> = HashMap::new();
            for (holder, now) in &current {
                by_id.entry(*now).or_default().push(holder.as_str());
            }
            let captured: HashSet<(&str, u32)> = saved
                .iter()
                .filter_map(|(owner, id)| Some((owner.as_str(), parse_paragraph_id(id)?)))
                .collect();
            let occurrence = |key: &str| {
                source
                    .as_deref()
                    .and_then(|source| source.view_of(key))
                    .map(|(occurrence, _)| occurrence)
            };
            let mut stale = Vec::new();
            let mut unpublished = Vec::new();
            for (owner, text) in saved {
                let Some(id) = parse_paragraph_id(text) else {
                    continue;
                };
                let moved = current.get(owner).is_some_and(|now| *now != id);
                let viewed = occurrence(owner);
                let taken = by_id.get(&id).is_some_and(|holders| {
                    holders.iter().any(|&holder| {
                        !captured.contains(&(holder, id))
                            && (viewed.is_none() || occurrence(holder) != viewed)
                    })
                });
                if moved || taken {
                    stale.push((owner.clone(), text.clone()));
                } else if let Some(found) =
                    claim(&claims, text, owner).filter(|claim| !claim.published)
                {
                    unpublished.push((format_paragraph_id(id), owner.as_str(), found.origin));
                }
            }
            (stale, unpublished)
        };
        if !unpublished.is_empty() {
            let mut txn = self.transact_for(&EditCtx::system(""));
            for (id, owner, origin) in unpublished {
                record_claim(&mut txn, &id, owner, origin, true);
            }
        }
        stale
    }

    /// The Word paragraph ID each paragraph of `story_id` saves with, in
    /// document order.
    pub fn story_paragraph_ids(&self, story_id: &str) -> EditResult<Vec<Option<String>>> {
        let source = self.source_index();
        let txn = self.yrs_doc().transact();
        self.story_paragraph_ids_in(&txn, story_id, source.as_deref())
    }

    pub(crate) fn story_paragraph_ids_in<T: ReadTxn>(
        &self,
        txn: &T,
        story_id: &str,
        source: Option<&SourceIndex>,
    ) -> EditResult<Vec<Option<String>>> {
        let story = match story_ref(txn, story_id) {
            Ok(story) => story,
            Err(crate::EditError::CellHasNoStory(_)) => return Ok(vec![None]),
            Err(error) => return Err(error),
        };
        Ok(pilcrows(&story, txn)
            .into_iter()
            .map(|(_, map)| {
                Pilcrow::read(story_id, map, txn)
                    .saved_id(source)
                    .map(|(id, _)| id)
            })
            .collect())
    }

    /// Every paragraph's session key, Word paragraph ID and anchors. Reads only.
    pub fn paragraph_identities(&self) -> ParagraphIdentities {
        let source = self.source_index();
        let txn = self.yrs_doc().transact();
        let claims = claims(&txn);
        let assignments = source_assignments(&txn);
        let scan = self.committed_scan(&txn);
        let id_origin = |id: &str, owner: &str| {
            claim(&claims, id, owner).map_or(ParagraphIdOrigin::Source, |claim| claim.origin)
        };
        let mut paragraphs: Vec<ParagraphIdentity> = scan
            .pilcrows
            .iter()
            .map(|pilcrow| {
                ooxml_opc::progress::tick();
                let saved = pilcrow.saved_id(source.as_deref());
                let seed = source
                    .as_deref()
                    .and_then(|source| source.seeded.get(&pilcrow.key));
                let root = scan.root(&pilcrow.story);
                ParagraphIdentity {
                    paragraph: pilcrow.session_ref(),
                    origin: if pilcrow.synthetic {
                        ParagraphOrigin::Synthetic
                    } else if seed.is_some() || (source.is_none() && pilcrow.source.is_some()) {
                        ParagraphOrigin::Source
                    } else {
                        ParagraphOrigin::Authored
                    },
                    id_origin: saved.as_ref().map(|(id, from_source)| {
                        if *from_source {
                            ParagraphIdOrigin::Source
                        } else {
                            id_origin(id, &pilcrow.key)
                        }
                    }),
                    ooxml_para_id: saved.map(|(id, _)| id),
                    source_story: source
                        .as_deref()
                        .and_then(|source| source.roots.get(root))
                        .cloned(),
                    source: source.as_deref().and_then(|source| {
                        let seed = seed.filter(|seed| seed.root == root)?;
                        Some(source.reference(&source.parts[seed.part?], seed.ordinal?))
                    }),
                }
            })
            .collect();
        if let Some(source) = source.as_deref() {
            for (part_index, occurrence) in source.unbacked() {
                let part = &source.parts[part_index];
                let owner = occurrence_owner(part, occurrence.ordinal);
                let (id, origin) = match assignments.get(&owner) {
                    Some(id) => (Some(id.clone()), Some(id_origin(id, &owner))),
                    None => {
                        let id = valid(occurrence.para_id.clone());
                        let origin = id.as_ref().map(|_| ParagraphIdOrigin::Source);
                        (id, origin)
                    }
                };
                let reference = source.reference(part, occurrence.ordinal);
                paragraphs.push(ParagraphIdentity {
                    paragraph: ParagraphRef::Source(reference.clone()),
                    origin: ParagraphOrigin::Source,
                    ooxml_para_id: id,
                    id_origin: origin,
                    source_story: Some(part.story(occurrence.item_id.as_deref())),
                    source: Some(reference),
                });
            }
        }
        drop(txn);
        ParagraphIdentities {
            session_id: self.session_id(),
            package_sha256: source.map(|source| source.package_sha256.clone()),
            paragraphs,
        }
    }

    /// Resolves an anchor to the paragraph that currently holds it: a session
    /// anchor by its session, story and key; a source anchor by its package,
    /// part and occurrence; a persisted anchor by its Word paragraph ID in its
    /// source story, nested tables and content controls included. Reads only.
    pub fn resolve_paragraph_anchor(&self, anchor: &ParagraphAnchor) -> AnchorResolution {
        if let ParagraphAnchor::Session { session_id, .. } = anchor
            && *session_id != self.session_id()
        {
            return AnchorResolution::Unsupported(AnchorUnsupported::ForeignSession);
        }
        let source = self.source_index();
        let txn = self.yrs_doc().transact();
        let scan = self.committed_scan(&txn);
        let by_key = |key: &str, story: Option<&str>| -> Vec<ParagraphRef> {
            scan.pilcrows
                .iter()
                .filter(|pilcrow| {
                    pilcrow.key == key && story.is_none_or(|story| pilcrow.story == story)
                })
                .map(Pilcrow::session_ref)
                .collect()
        };
        let matches = match anchor {
            ParagraphAnchor::Session { story, para_id, .. } => by_key(para_id, Some(story)),
            ParagraphAnchor::Source(reference) => {
                let Some(source) = source.as_deref() else {
                    return AnchorResolution::Unsupported(AnchorUnsupported::NoSourcePackage);
                };
                if source.package_sha256 != reference.package_sha256 {
                    return AnchorResolution::Unsupported(AnchorUnsupported::ForeignPackage);
                }
                match source.part(&reference.part_uri) {
                    Some(part) => match part.backed.get(&reference.paragraph_ordinal) {
                        Some(views) => views
                            .iter()
                            .map(|key| by_key(key, None))
                            .find(|matches| !matches.is_empty())
                            .unwrap_or_default(),
                        None if part.occurrence(reference.paragraph_ordinal).is_some() => {
                            vec![ParagraphRef::Source(reference.clone())]
                        }
                        None => Vec::new(),
                    },
                    None => Vec::new(),
                }
            }
            ParagraphAnchor::Persisted { story, para_id } => {
                let Some(source) = source.as_deref() else {
                    return AnchorResolution::Unsupported(AnchorUnsupported::NoSourcePackage);
                };
                let Some(target) = parse_paragraph_id(para_id) else {
                    return AnchorResolution::Missing;
                };
                let mut matches: Vec<ParagraphRef> = source
                    .first_views(scan.pilcrows.iter().filter(|pilcrow| {
                        source.roots.get(scan.root(&pilcrow.story)) == Some(story)
                            && pilcrow
                                .saved_id(Some(source))
                                .and_then(|(id, _)| parse_paragraph_id(&id))
                                == Some(target)
                    }))
                    .into_iter()
                    .map(Pilcrow::session_ref)
                    .collect();
                let assignments = source_assignments(&txn);
                for (part_index, occurrence) in source.unbacked() {
                    let part = &source.parts[part_index];
                    if part.story(occurrence.item_id.as_deref()) != *story {
                        continue;
                    }
                    let id = assignments
                        .get(&occurrence_owner(part, occurrence.ordinal))
                        .cloned()
                        .or_else(|| valid(occurrence.para_id.clone()));
                    if id.as_deref().and_then(parse_paragraph_id) == Some(target) {
                        matches.push(ParagraphRef::Source(
                            source.reference(part, occurrence.ordinal),
                        ));
                    }
                }
                matches
            }
        };
        match <[ParagraphRef; 1]>::try_from(matches) {
            Ok([paragraph]) => AnchorResolution::Found(paragraph),
            Err(matches) if matches.is_empty() => AnchorResolution::Missing,
            Err(matches) => AnchorResolution::Ambiguous(matches),
        }
    }

    fn save_raw_marks(&self, txn: &Transaction<'_>) -> SeedRawMarks {
        let mut indexes = HashMap::new();
        let mut marks: Vec<_> = self
            .resolve_raw_marks_in(txn)
            .into_iter()
            .filter_map(|mut mark| {
                let index = indexes
                    .entry(mark.story.clone())
                    .or_insert_with(|| {
                        self.build_story_indexes_in(&mark.story, txn)
                            .ok()
                            .map(|(_, paragraphs)| paragraphs)
                    })
                    .as_ref()?;
                let (unit, start) = index.unit_at(mark.offset);
                mark.offset -= start;
                Some((unit, mark))
            })
            .collect();
        marks.sort_unstable_by(|(left_unit, left), (right_unit, right)| {
            (&left.story, left_unit, left.offset, left.ordinal, &left.xml).cmp(&(
                &right.story,
                right_unit,
                right.offset,
                right.ordinal,
                &right.xml,
            ))
        });
        marks
    }

    fn live_save_seed_states(&self, stories: HashMap<String, Arc<StoryState>>) -> SeedStates {
        SeedStates {
            stories,
            patch_table_styles: self
                .source_metadata()
                .map(|metadata| metadata.patch_table_styles().clone())
                .unwrap_or_default(),
            raw_marks: None,
            fills: None,
        }
    }

    /// Caches save seed states without reseeding, declining a document of
    /// more than `max_paragraphs` paragraphs or a package of more than
    /// `max_inflated_bytes` bytes, packed or as its parts declare them
    /// inflated, and stopping once the media URLs and text its stories hold,
    /// counted at every use, would take more than that; returns whether they
    /// are known.
    pub fn prime_save_seed_states(&self, max_paragraphs: u32, max_inflated_bytes: u32) -> bool {
        self.prime_save_seed_states_slice(max_paragraphs, max_inflated_bytes, u32::MAX)
            == PrimeSlice::Known
    }

    /// [`Self::prime_save_seed_states`], a slice at a time: digests stories until about
    /// `max_bytes` canonical bytes went in, then stops and keeps its progress for the next call.
    /// A commit between slices drops the progress and declines, as a prime of the edited
    /// session would.
    pub fn prime_save_seed_states_slice(
        &self,
        max_paragraphs: u32,
        max_inflated_bytes: u32,
        max_bytes: u32,
    ) -> PrimeSlice {
        self.prime_save_seed_states_slice_with(
            max_paragraphs,
            max_inflated_bytes,
            max_bytes,
            PRIME_SLICE_SEGMENTS,
        )
    }

    /// [`Self::prime_save_seed_states_slice`] with a given segments-per-slice count.
    pub(crate) fn prime_save_seed_states_slice_with(
        &self,
        max_paragraphs: u32,
        max_inflated_bytes: u32,
        max_bytes: u32,
        segments_per_slice: usize,
    ) -> PrimeSlice {
        let mut progress = self.prime_progress.lock().unwrap();
        self.prime_last_slice_cost.store(0, Ordering::Relaxed);
        let mut cost = 0u64;
        let mut left = max_bytes as usize;
        let outcome = self.prime_slice_step(
            &mut progress,
            max_paragraphs,
            max_inflated_bytes,
            max_bytes,
            segments_per_slice,
            &mut cost,
            &mut left,
        );
        self.prime_last_slice_cost.store(cost, Ordering::Relaxed);
        #[cfg(test)]
        self.prime_last_slice_left
            .store(left as u64, Ordering::Relaxed);
        outcome
    }

    /// What the last [`Self::prime_save_seed_states_slice`] call charged against its
    /// `max_bytes`, story and segment costs and any overshoot included; 0 for a call that
    /// charged nothing.
    pub fn prime_last_slice_cost(&self) -> u64 {
        self.prime_last_slice_cost.load(Ordering::Relaxed)
    }

    fn prime_slice_step(
        &self,
        progress: &mut Option<PrimeProgress>,
        max_paragraphs: u32,
        max_inflated_bytes: u32,
        max_bytes: u32,
        segments_per_slice: usize,
        cost: &mut u64,
        left: &mut usize,
    ) -> PrimeSlice {
        let sliced = max_bytes != u32::MAX;
        let bytes = match self.source.lock().unwrap().as_ref() {
            Some(SourcePackage::Ready(index)) if index.seed_states_initialized() => {
                *progress = None;
                return PrimeSlice::Known;
            }
            Some(SourcePackage::Ready(index)) => index.bytes(),
            Some(SourcePackage::Pending(bytes, _)) => bytes.clone(),
            None => {
                *progress = None;
                return PrimeSlice::Declined;
            }
        };
        let txn = self.yrs_doc().transact();
        let epoch = self.epoch.load(Ordering::Relaxed);
        if progress
            .as_ref()
            .is_some_and(|progress| progress.epoch != epoch)
        {
            *progress = None;
            return PrimeSlice::Declined;
        }
        if progress.is_none() {
            if !self.unchanged_since_seeded() || self.media.lock().unwrap().is_none() {
                return PrimeSlice::Declined;
            }
            if bytes.as_ref().len() as u64 > u64::from(max_inflated_bytes) {
                return PrimeSlice::Declined;
            }
            let Ok(package) = ooxml_opc::RetainedPackage::from_bytes(bytes) else {
                return PrimeSlice::Declined;
            };
            let inflated = package.parts().map(|(_, size)| size);
            if inflated.fold(0u64, u64::saturating_add) > u64::from(max_inflated_bytes) {
                return PrimeSlice::Declined;
            }
            *progress = Some(PrimeProgress {
                epoch,
                max_paragraphs,
                phase: PrimePhase::Scan,
                budget: Some((max_inflated_bytes as usize).max(1)),
                stories: std::collections::VecDeque::new(),
                roots: HashMap::new(),
                anchors: HashMap::new(),
                comments: HashMap::new(),
                states: HashMap::new(),
                current: None,
                scan: None,
                kept: HashMap::new(),
            });
            if sliced {
                return PrimeSlice::Pending;
            }
        }
        let Some(state) = progress.as_mut() else {
            return PrimeSlice::Declined;
        };
        if state.phase == PrimePhase::Scan {
            let limit = if sliced {
                segments_per_slice.max(1)
            } else {
                usize::MAX
            };
            let cached = if state.scan.is_none() {
                self.scan_cache
                    .0
                    .lock()
                    .unwrap()
                    .as_ref()
                    .filter(|(cached, _)| *cached == epoch)
                    .map(|(_, scan)| Arc::clone(scan))
            } else {
                None
            };
            let scan = match cached {
                Some(scan) => scan,
                None => {
                    let builder = state.scan.get_or_insert_with(|| ScanBuilder::new(&txn));
                    match builder.advance(&txn, limit) {
                        Some(true) => {}
                        Some(false) => return PrimeSlice::Pending,
                        None => {
                            *progress = None;
                            return PrimeSlice::Declined;
                        }
                    }
                    let finished = state.scan.take().and_then(|builder| builder.finish(&txn));
                    let Some((scan, kept)) = finished else {
                        *progress = None;
                        return PrimeSlice::Declined;
                    };
                    let scan = Arc::new(scan);
                    *self.scan_cache.0.lock().unwrap() = Some((epoch, Arc::clone(&scan)));
                    state.kept = kept;
                    scan
                }
            };
            if scan.pilcrows.len() > state.max_paragraphs as usize {
                *progress = None;
                return PrimeSlice::Declined;
            }
            let Some(source) = self.source_index() else {
                *progress = None;
                return PrimeSlice::Declined;
            };
            if source.seed_states_initialized() {
                *progress = None;
                return PrimeSlice::Known;
            }
            if !source.opened_under_own_digest() {
                *progress = None;
                return PrimeSlice::Declined;
            }
            state.stories = scan.stories.iter().cloned().collect();
            state.roots = scan
                .stories
                .iter()
                .map(|story| (story.clone(), scan.root(story).to_owned()))
                .collect();
            state.phase = PrimePhase::Anchors;
            if sliced {
                return PrimeSlice::Pending;
            }
        }
        if state.phase == PrimePhase::Anchors {
            state.anchors = crate::canonical::comment_anchors_by_story(&txn);
            state.phase = PrimePhase::Stories;
            if sliced {
                return PrimeSlice::Pending;
            }
        }
        loop {
            if state.current.is_none() {
                let Some(story) = state.stories.pop_front() else {
                    let stories = std::mem::take(&mut state.states);
                    *progress = None;
                    let Some(source) = self.source_index() else {
                        return PrimeSlice::Declined;
                    };
                    source.seed_states_or(|| self.live_save_seed_states(stories));
                    return PrimeSlice::Known;
                };
                let anchors = state.anchors.remove(&story).unwrap_or_default();
                let comments = crate::canonical::resolve_comment_anchors(&txn, &anchors);
                *left = left.saturating_sub(PRIME_STORY_COST);
                *cost = cost.saturating_add(PRIME_STORY_COST as u64);
                let kept = state.kept.remove(&story);
                let cursor = || match kept {
                    Some(segments) => Some(crate::StorySegmentCursor::Diffs(segments.into_iter())),
                    None => self.story_segment_cursor_in(&txn, &story).ok(),
                };
                match StoryFingerprint::start_from(
                    self,
                    &story,
                    &comments,
                    state.budget,
                    None,
                    segments_per_slice,
                    cursor,
                ) {
                    Some(fingerprint) => {
                        let large = fingerprint.cursor.len() > segments_per_slice;
                        state.comments.insert(story.clone(), comments);
                        state.current = Some((story, fingerprint));
                        if large && sliced {
                            return PrimeSlice::Pending;
                        }
                    }
                    None => {
                        if state.budget == Some(0) {
                            *progress = None;
                            return PrimeSlice::Declined;
                        }
                        if *left == 0 {
                            return PrimeSlice::Pending;
                        }
                        continue;
                    }
                }
            }
            let Some((_, fingerprint)) = state.current.as_mut() else {
                continue;
            };
            let before = fingerprint.charged;
            let advanced = fingerprint.advance(&txn, &mut state.budget, (*left).max(1));
            let charged = fingerprint.charged - before;
            *cost = cost.saturating_add(charged);
            *left = left.saturating_sub(usize::try_from(charged).unwrap_or(usize::MAX));
            if fingerprint.vanished {
                *progress = None;
                return PrimeSlice::Declined;
            }
            if let Some((false, _)) = advanced {
                return PrimeSlice::Pending;
            }
            let Some((story, fingerprint)) = state.current.take() else {
                continue;
            };
            let comments = state.comments.remove(&story).unwrap_or_default();
            if let Some((true, _)) = advanced {
                if let Some((fingerprint, units, _)) = fingerprint.finish() {
                    let root = state.roots.get(&story).cloned().unwrap_or_default();
                    let story_state = Arc::new(StoryState {
                        root,
                        fingerprint,
                        units,
                        comments,
                    });
                    state.states.insert(story, story_state);
                }
            }
            if state.budget == Some(0) {
                *progress = None;
                return PrimeSlice::Declined;
            }
            if *left == 0 {
                return PrimeSlice::Pending;
            }
        }
    }

    /// The paragraph IDs a save of this session applies; see
    /// [`ParagraphSavePlan`]. A part is patched in place only when every
    /// story seeded from it, nested ones included, gives the save projection
    /// exactly what it gave as seeded (see [`StoryState`]), so that its source
    /// bytes are what a save would write, IDs aside.
    pub fn paragraph_save_plan(&self) -> ParagraphSavePlan {
        self.paragraph_save_plan_with_local_provenance(false, &mut 0, None, false, true)
    }

    pub(crate) fn capture_comparison_save_seed(&self) {
        if let Some(source) = self.source_index() {
            let txn = self.yrs_doc().transact();
            source.seed_states_or(|| {
                let stories = story_states_within(self, &txn, None).unwrap_or_default();
                let mut seeded = self.live_save_seed_states(stories);
                seeded.raw_marks = Some(self.save_raw_marks(&txn));
                seeded
            });
        }
    }

    pub(crate) fn matches_selective_save_seed(
        &self,
        source: &SourceIndex,
        selected: &BTreeSet<String>,
        reseed_raw_marks: bool,
    ) -> bool {
        let seed = source.seed_states.get_or_init(|| source.reseeded(true));
        let raw_marks = seed.raw_marks.as_ref().or_else(|| {
            let reseeded = || source.reseeded(true).raw_marks;
            reseed_raw_marks
                .then(|| source.seed_raw_marks.get_or_init(reseeded).as_ref())
                .flatten()
        });
        let Some(raw_marks) = raw_marks else {
            return false;
        };
        let seeded = &seed.stories;
        let txn = self.yrs_doc().transact();
        let Some(live) = story_states_within(self, &txn, None) else {
            return false;
        };
        seeded.contains_key("body")
            && live.len() == seeded.len()
            && *raw_marks == self.save_raw_marks(&txn)
            && seeded.iter().all(|(story, was)| {
                let Some(now) = live.get(story) else {
                    return false;
                };
                if story != "body" {
                    return was.same_projection(now);
                }
                was.root == now.root
                    && (was.comments == now.comments || was.same_commented_suffix(now))
                    && was.units.len() == now.units.len()
                    && was.units.iter().zip(&now.units).all(|(was, now)| {
                        was.same_projection(now)
                            || (was.key.as_ref().is_some_and(|key| selected.contains(key))
                                && was.same_except_runs(now))
                    })
            })
    }

    /// The body paragraphs with a new page number whose source does not surely hold every number
    /// in place.
    pub(crate) fn unplaced_page_numbers(&self, source: &SourceIndex) -> HashSet<String> {
        let live = story_states_within(self, &self.yrs_doc().transact(), None).unwrap_or_default();
        let seeded = units_by_key(source.seed_states());
        NumberEdits::read(source, &seeded, &units_by_key(&live)).unplaced
    }

    /// Source ordinals of the paragraphs seeded into `story`.
    pub(crate) fn seeded_ordinals(&self, story: &str) -> BTreeSet<u32> {
        let Some(source) = self.source_index() else {
            return BTreeSet::new();
        };
        source
            .seed_states()
            .get(story)
            .map_or_else(BTreeSet::new, |state| state.ordinals(&source).collect())
    }

    /// [`Self::seeded_ordinals`] of every story.
    pub(crate) fn seeded_ordinals_by_story(&self) -> HashMap<String, BTreeSet<u32>> {
        let Some(source) = self.source_index() else {
            return HashMap::new();
        };
        (source.seed_states().iter())
            .map(|(story, state)| (story.clone(), state.ordinals(&source).collect()))
            .collect()
    }

    /// Source ordinals of the paragraphs of `part` that stand in the cells of each of `rows` rows
    /// now, at any depth. `cells` names the row of each cell's story.
    pub(crate) fn ordinals_in_rows<T: ReadTxn>(
        &self,
        txn: &T,
        part: &str,
        cells: &HashMap<&str, usize>,
        rows: usize,
    ) -> Vec<BTreeSet<u32>> {
        let mut held = vec![BTreeSet::new(); rows];
        let Some(source) = self.source_index() else {
            return held;
        };
        let scan = Scan::new(txn);
        for pilcrow in &scan.pilcrows {
            let mut around = std::iter::successors(Some(&pilcrow.story), |story| {
                scan.parents.get(story.as_str())
            });
            if let Some(((index, ordinal), 0)) = source.view_of(&pilcrow.key)
                && source.parts[index].path() == part
                && let Some(row) = around.find_map(|story| cells.get(story.as_str()))
            {
                held[*row].insert(ordinal);
            }
        }
        held
    }

    pub(crate) fn first_unseeded_story(&self) -> Option<String> {
        let source = self.source_index()?;
        let seeded = source.seed_states();
        let txn = self.doc.transact();
        let stories = txn.get_map(crate::STORIES)?;
        crate::live_stories(&stories, &txn)
            .map(|(id, _)| id)
            .filter(|id| !seeded.contains_key(*id))
            .min()
            .map(str::to_owned)
    }

    #[doc(hidden)]
    pub fn paragraph_save_plan_from_records(&self) -> ParagraphSavePlan {
        self.paragraph_save_plan_with_local_provenance(true, &mut 0, None, false, true)
    }

    /// Records which headers and footers the shared document holds as a peer fills this one.
    pub(crate) fn note_headers_when_filled(&self) {
        let txn = self.doc.transact();
        let headers = txn
            .get_map(crate::STORIES)
            .map(|stories| {
                stories
                    .keys(&txn)
                    .filter(|story| story.starts_with("hf:"))
                    .map(str::to_owned)
                    .collect()
            })
            .unwrap_or_default();
        *self.headers_when_filled.lock().unwrap() = Some(headers);
    }

    /// The header and footer parts that the version which filled the shared document did not
    /// read. No story holds them, so a save keeps their bytes. A story deleted since is not one.
    fn unread_headers(
        &self,
        source: &SourceIndex,
        live: &HashMap<String, Arc<StoryState>>,
    ) -> Vec<String> {
        let filled = self.headers_when_filled.lock().unwrap();
        let Some(filled) = filled.as_ref() else {
            return Vec::new();
        };
        let known =
            |root: &String| filled.contains(root) || live.values().any(|state| state.root == *root);
        let headers = source.headers();
        let mut unread: Vec<String> = headers
            .iter()
            .filter(|(_, path)| {
                !headers
                    .iter()
                    .any(|(root, other)| other == path && known(root))
            })
            .map(|(_, path)| path.clone())
            .collect();
        unread.dedup();
        unread
    }

    pub(crate) fn paragraph_save_plan_with_local_provenance(
        &self,
        use_local_provenance: bool,
        provenance_net: &mut u32,
        page_numbers: Option<&mut Option<S13PageNumbers>>,
        checkboxes: bool,
        // Whether a line that took over a like field of a removed one is written from the model, and
        // whether the document says where each break of the body belongs.
        like_fields: bool,
    ) -> ParagraphSavePlan {
        let Some(source) = self.source_index() else {
            return ParagraphSavePlan::default();
        };
        let txn = self.yrs_doc().transact();
        let assignments = source_assignments(&txn);
        let scan = self.committed_scan(&txn);
        let by_key: HashMap<&str, &Pilcrow> = scan
            .pilcrows
            .iter()
            .map(|pilcrow| (pilcrow.key.as_str(), pilcrow))
            .collect();
        let marks_by_story = OnceCell::new();
        let story_marks = |story: &str| {
            let by_story = || {
                let mut marks = HashMap::<&str, breaks::Marks<'_>>::new();
                for (key, mark) in &by_key {
                    let story = marks.entry(mark.story.as_str()).or_default();
                    story.insert(key, mark);
                }
                marks
            };
            marks_by_story.get_or_init(by_story).get(story)
        };
        let unchanged = self.unchanged_since_seeded() && source.opened_under_own_digest();
        let ready = if unchanged {
            source.seed_states.get().map(|seeded| &seeded.stories)
        } else {
            Some(source.seed_states())
        };
        let ready_units = ready.map(units_by_key);
        let live = if by_key.len() == scan.pilcrows.len() {
            story_states_in(
                self,
                &txn,
                ready
                    .zip(ready_units.as_ref())
                    .map(|(stories, units)| SaveSeeds { stories, units }),
            )
        } else {
            self.save_story_states.lock().unwrap().clear();
            story_states_within(self, &txn, None).unwrap_or_default()
        };
        let mut plan = ParagraphSavePlan {
            assignments: source
                .unbacked()
                .filter_map(|(part_index, occurrence)| {
                    let part = &source.parts[part_index];
                    let id = assignments.get(&occurrence_owner(part, occurrence.ordinal))?;
                    Some((part.path().to_owned(), occurrence.ordinal, id.clone()))
                })
                .collect(),
            patched_parts: Vec::new(),
            spliced_parts: Vec::new(),
            section_spliced_parts: Vec::new(),
            whole_parts: Vec::new(),
            touched_parts: Vec::new(),
            unedited_parts: Vec::new(),
            edited_parts: Vec::new(),
            field_origins: Vec::new(),
            break_places: None,
        };
        let metadata = self.source_metadata();
        let provenance = if use_local_provenance {
            self.provenance_snapshot()
        } else {
            crate::provenance::Provenance::default()
        };
        let seeded = if let Some(ready) = ready {
            ready
        } else {
            source.seed_states_or(|| self.live_save_seed_states(live.clone()))
        };
        let seeded_units = ready_units.unwrap_or_else(|| units_by_key(seeded));
        let live_units = units_by_key(&live);
        let edits = page_numbers
            .as_ref()
            .map(|_| NumberEdits::read(&source, &seeded_units, &live_units))
            .filter(|edits| !edits.numbers.is_empty());
        let (opened, opened_units) = (seeded, &seeded_units);
        let states = edits.as_ref().map(|edits| edits.states(seeded, &live));
        let states_units = states.as_ref().map(units_by_key);
        let seeded = states.as_ref().unwrap_or(opened);
        let seeded_units = states_units.as_ref().unwrap_or(opened_units);
        let numbers = edits.and_then(|edits| edits.plan(&source));
        let mut equal_output: HashMap<usize, Vec<_>> = HashMap::new();
        for key in provenance.equal_output_candidates() {
            let Some(((index, ordinal), 0)) = source.view_of(key) else {
                continue;
            };
            if !source.parts[index].as_written {
                continue;
            }
            let Some((&(story, was), &(live_story, now))) =
                seeded_units.get(key).zip(live_units.get(key))
            else {
                continue;
            };
            if story == live_story
                && was.same_projection(now)
                && let Some(proof) = provenance.prove(self, &txn, story, key)
            {
                equal_output
                    .entry(index)
                    .or_default()
                    .push((ordinal, proof));
            }
        }
        let stories_of = |states: &HashMap<String, Arc<StoryState>>, part: &SourcePart| {
            part_stories(states, part)
                .into_iter()
                .map(|(story, state)| (story.clone(), (state.fingerprint, state.comments.clone())))
                .collect::<BTreeMap<_, _>>()
        };
        let positions = OnceCell::new();
        // The shared document and the source decide this, never what this session knows, so that
        // whoever saves writes the same.
        let (fills, starts) = (OnceCell::new(), OnceCell::new());
        // Whether the part `root` was read from holds passages only some may edit: what is put back
        // there can come to lie on the other side of a marker, so only the markers are told by it.
        let beside_passages = |root: &str| {
            let mut parts = source.parts.iter().filter(|part| part.holds_root(root));
            parts.any(|part| {
                let xml = OnceCell::new();
                part.holds_permission(|| xml.get_or_init(|| source.part_xml(part)).as_deref())
            })
        };
        let fill = |story: &str| {
            let fills: &Option<HashMap<_, _>> = fills.get_or_init(|| {
                if by_key.len() != scan.pilcrows.len() {
                    return None;
                }
                let made = MadeParagraphs::read(&txn, &by_key);
                let lasts: HashMap<_, _> = scan
                    .pilcrows
                    .iter()
                    .map(|pilcrow| (pilcrow.story.as_str(), &pilcrow.map))
                    .collect();
                opened
                    .iter()
                    .map(|(story, state)| {
                        let marks = state.units.iter().filter(|unit| unit.key.is_some());
                        let mut places: Vec<u32> = marks.map(|unit| unit.end).collect();
                        let ends = places.iter().copied().collect();
                        let end = places.last().copied().unwrap_or_default();
                        // A page break of the last line was opened behind its mark.
                        let tail = split_tail(&state.units).1;
                        places.extend(tail.and_then(|tail| tail.end.checked_sub(1)));
                        let last = lasts.get(story.as_str()).copied();
                        let kept = state.units.iter().filter_map(|unit| {
                            let pilcrow = by_key.get(unit.key.as_deref()?)?;
                            Some((unit.end, pilcrow.story.as_str(), &pilcrow.map))
                        });
                        let asked = Cell::new(false);
                        let begins = |first| {
                            asked.set(true);
                            let positions = positions
                                .get_or_init(|| crate::provenance::UnitPositions::new(&txn));
                            let marks = last.map(|mark| (end, mark));
                            let kept = kept.clone().filter(|(_, held_in, _)| held_in == story);
                            let kept = kept.map(|(place, _, mark)| (place, mark));
                            let marks: Vec<_> = marks.into_iter().chain(kept).collect();
                            positions.first_unit(story, &places, &marks) == Some(first)
                        };
                        let first = crate::provenance::story_fill(
                            &txn,
                            story,
                            (end, last),
                            made.at_most(story),
                            kept.clone(),
                            &ends,
                            begins,
                        )?;
                        let markers_only =
                            first.is_some() && asked.get() && beside_passages(&state.root);
                        Some((story.as_str(), first.map(|first| (first, markers_only))))
                    })
                    .collect()
            });
            let (first, markers_only) = fills.as_ref()?.get(story).copied().flatten()?;
            let starts = starts.get_or_init(|| crate::provenance::story_starts(&txn));
            (starts.get(story) == Some(&first)).then_some((first, markers_only))
        };
        let (first_units, lasts) = (RefCell::new(HashMap::new()), OnceCell::new());
        let first_unit = |name: &str, places: &[u32]| -> Option<yrs::ID> {
            if let Some(first) = first_units.borrow().get(name) {
                return *first;
            }
            let find = || {
                let units = seeded.get(name)?.units.iter();
                let kept = units.filter_map(|unit| {
                    let pilcrow = by_key.get(unit.key.as_deref()?)?;
                    (pilcrow.story == name).then_some((unit.end, &pilcrow.map))
                });
                let last = lasts.get_or_init(|| {
                    let marks = scan.pilcrows.iter();
                    marks
                        .map(|mark| (mark.story.as_str(), &mark.map))
                        .collect::<HashMap<_, _>>()
                });
                let last = last.get(name).map(|mark| (places.last(), *mark));
                let last = last.and_then(|(end, mark)| Some((*end?, mark)));
                let marks: Vec<_> = last.into_iter().chain(kept).collect();
                let positions =
                    positions.get_or_init(|| crate::provenance::UnitPositions::new(&txn));
                positions.first_unit(name, places, &marks)
            };
            let first = find();
            first_units.borrow_mut().insert(name.to_owned(), first);
            first
        };
        let living = OnceCell::new();
        // What was written into a story when the file was opened. The session that did so keeps that,
        // and so does one that joined by filling a seed of the same file.
        // Another one knows it too if it holds the same file, which the entry of the first tells.
        let nested = |branch: &Branch| match branch.id() {
            BranchID::Nested(id) => Some(id),
            BranchID::Root(_) => None,
        };
        let filled = |name: &str| {
            let (clock, len) = metadata.as_ref()?.seed_identity(name)?;
            let story = nested(crate::story_text(&txn, name)?.as_ref())?;
            let client = story.client.get();
            let own = (client == self.client_id() || self.joined_as_seeded(client))
                && story.clock < clock;
            let first = yrs::ID::new(story.client, clock);
            own.then_some(crate::provenance::Fill { first, len })
        };
        let same_file = RefCell::new(HashMap::new());
        let filled = |name: &str| {
            let told = || {
                // A session that filled a document itself and then met this one noted them as well.
                let noted = metadata.as_ref().and_then(|own| own.field_source.as_ref());
                let read = || source.seed_states.get()?.fills.as_ref();
                let fills = noted.map(|(_, fills)| fills).or_else(read)?;
                let (clock, len) = *fills.ranges.get(name)?;
                let story = nested(crate::story_text(&txn, name)?.as_ref())?;
                let same = || {
                    let entry = crate::map_string(&txn.get_map(SESSION)?, &txn, FIELD_SOURCE);
                    Some(entry? == source.field_source(story.client, fills)?)
                };
                let mut known = same_file.borrow_mut();
                let same = *known
                    .entry(story.client)
                    .or_insert_with(|| same() == Some(true));
                let first = yrs::ID::new(story.client, clock);
                (same && story.clock < clock).then_some(crate::provenance::Fill { first, len })
            };
            filled(name).or_else(told)
        };
        let shown_changes = RefCell::new(HashMap::new());
        let unread = self.unread_headers(&source, &live);
        'parts: for (index, part) in source.parts.iter().enumerate() {
            if seeded.is_empty() {
                continue;
            }
            if unread.iter().any(|path| path == part.path()) {
                continue;
            }
            let patch_source = OnceCell::new();
            let load_source = || {
                patch_source
                    .get_or_init(|| source.part_xml(part).map(ParagraphPatchSource::new))
                    .as_ref()
            };
            let load_xml = || load_source().map(ParagraphPatchSource::as_str);
            let mut told = Vec::new();
            if holds_field(seeded, part) && source.holds_field_data(part) {
                let (states, units) = ([seeded, &live], [seeded_units, &live_units]);
                let fills = part_stories(seeded, part).into_keys();
                let fills = fills.filter_map(|name| Some((name.as_str(), filled(name)?)));
                let mark = |key: &str| nested(by_key.get(key)?.map.as_ref());
                let origins;
                (origins, told) = field_origins(part, states, units, fills.collect(), mark, || {
                    positions.get_or_init(|| crate::provenance::UnitPositions::new(&txn))
                });
                plan.field_origins.extend(origins);
                if !like_fields {
                    told.clear();
                }
            }
            let mut line_breaks = breaks::TellBreaks::default();
            let mut breaks_told = BTreeSet::new();
            if like_fields && part.kind == SourceStoryKind::Body {
                let edited =
                    |was: &StoryState, now: &StoryState| was.fingerprint != now.fingerprint;
                let stories = part_stories(seeded, part).into_iter();
                let stories =
                    stories.filter_map(|(story, was)| Some((story, was, live.get(story)?)));
                let (body, others): (Vec<_>, Vec<_>) = stories
                    .filter(|(story, was, now)| *story == "body" || edited(was, now))
                    .partition(|(story, ..)| *story == "body");
                let none = breaks::Marks::new();
                let ordinal = |line: &str| {
                    #[cfg(test)]
                    BREAK_LINES.with(|lines| lines.set(lines.get() + 1));
                    let ((of, ordinal), view) = source.view_of(line)?;
                    (of == index && view == 0).then_some(ordinal)
                };
                let line_xml = |at| load_source()?.paragraph_xml(part.occurrence(at)?.tag.start);
                for (story, was, now) in body.into_iter().chain(others) {
                    let told = breaks::told(
                        story,
                        [was, now],
                        [seeded_units, &live_units],
                        ordinal,
                        line_xml,
                        story_marks(story).unwrap_or(&none),
                        || Some(fill(story)?.0),
                        || positions.get_or_init(|| crate::provenance::UnitPositions::new(&txn)),
                    );
                    if let Some(told) = told {
                        line_breaks.extend(told);
                        breaks_told.insert(story.as_str());
                    } else if story == "body" && breaks::holds_any([was, now], seeded_units) {
                        plan.break_places = Some(Vec::new());
                        break;
                    }
                }
                if !breaks_told.is_empty() {
                    line_breaks.lines.sort_unstable_by_key(|(line, ..)| *line);
                    let places = std::mem::take(&mut line_breaks.places);
                    plan.break_places = Some(places).filter(|places| !places.is_empty());
                }
            }
            let numbers = numbers
                .as_ref()
                .filter(|numbers| numbers.part == part.path());
            let numbered_source = OnceCell::new();
            // The part with the new numbers, whose length moves the paragraphs behind them.
            let load_numbered = |numbers: &S13PageNumbers| {
                let read = || {
                    let xml = numbers.write(load_xml()?.as_bytes())?;
                    let xml = String::from_utf8(xml).ok()?;
                    let occurrences = paragraph_occurrences(&xml)?;
                    Some((ParagraphPatchSource::new(xml), occurrences))
                };
                numbered_source.get_or_init(read).as_ref()
            };
            let spots = || {
                part.spots
                    .get_or_init(|| load_xml().and_then(UnusualSpots::find))
                    .as_ref()
            };
            let holds_spot = |ordinal| spots().is_none_or(|spots| spots.holds(ordinal));
            let needs_model = |ordinal| spots().is_none_or(|spots| spots.needs_model(ordinal));
            let (mut patched_equal, mut anew) = (Vec::new(), Vec::<u32>::new());
            let isolated = (!equal_output.contains_key(&index)
                && !plan.assignments.iter().any(|a| a.0 == part.path()))
            .then_some(self);
            // The stories left: one of a deleted table or control stays behind.
            let reached = OnceCell::new();
            let reached = || reached.get_or_init(|| part_stories(&live, part));
            // The controls whose value is written instead of their lines.
            let set = OnceCell::new();
            let set =
                || set.get_or_init(|| changed_controls(&part_stories(seeded, part), reached()));
            let stands = |story: &str| {
                reached().contains_key(&story.to_owned())
                    && !set().iter().any(|control| lies_in(story, control))
            };
            // Whether the line `key` that shows nothing went with a decision on its mark: no line
            // carries the source ID it was opened with, and none ends in the change it stood in. An
            // ID that more lines were opened with tells of this one only on its own mark.
            let gone_at = |key: &str, was: &UnitState| {
                let living =
                    living.get_or_init(|| LivingMarks::read(&txn, by_key.values().copied()));
                let Some(line) = by_key.get(key).filter(|line| line.allocated.is_none()) else {
                    return false;
                };
                let own = source.seeded.get(key);
                let own = own.and_then(|seed| seed.source_para_id.as_deref());
                let opened = |own: &str| {
                    let seeds = source.seeded.values();
                    let ids = seeds.filter_map(|seed| seed.source_para_id.as_deref());
                    ids.filter(|id| *id == own).count()
                };
                let carried = |own: &str| {
                    line.source.is_some() || living.sources.contains(own) && opened(own) == 1
                };
                own.is_some_and(|own| !living.sources.is_empty() && !carried(own))
                    && changes_of_mark(was).is_some_and(|changes| {
                        !changes.is_empty() && changes.is_disjoint(&living.changes)
                    })
            };
            // The changes a paragraph shows, by its address: `seeded` and `live` stay as they are here.
            let shown = |unit: &UnitState| {
                let mut read = shown_changes.borrow_mut();
                let changes = read.entry(std::ptr::from_ref(unit)).or_insert_with(|| {
                    let segments = unit.segments.as_deref().unwrap_or_default();
                    Rc::new(crate::queries::shown_changes(segments))
                });
                Rc::clone(changes)
            };
            // Which units of the source paragraph are left, and where, by the names `name` gives
            // the paragraphs of a story.
            let stayed_in = |ordinal: u32, name: &NameParagraph<'_>, every: bool| {
                (every || part.holds_change(load_xml)).then_some(())?;
                let start = part.occurrence(ordinal)?.tag.start;
                let xml = load_source()?.paragraph_xml(start)?;
                (every || docx_parse::serializer::holds_unwritten(xml)).then_some(())?;
                let [key] = part.backed.get(&ordinal)?.as_slice() else {
                    return None;
                };
                let &(story, was) = seeded_units.get(key.as_str())?;
                stands(story).then_some(())?;
                let (first, markers_only) = fill(story)?;
                let width = inline_width(was.segments.as_deref()?);
                let mark = yrs::ID::new(first.client, first.clock.checked_add(was.end)?);
                let start = mark.clock.checked_sub(width)?;
                let opened = &seeded.get(story)?.units;
                let ahead = opened.partition_point(|unit| unit.end < was.end);
                let ahead = match opened[..ahead].last() {
                    Some(unit) => Some(first.clock.checked_add(unit.end)?),
                    None => None,
                };
                let positions =
                    positions.get_or_init(|| crate::provenance::UnitPositions::new(&txn));
                // A line that shows nothing goes with its mark.
                (width > 0 || positions.holds(mark)).then_some(())?;
                let runs = crate::provenance::stayed_units(
                    positions,
                    story,
                    yrs::ID::new(first.client, start),
                    width,
                )?;
                let units = &live.get(story)?.units;
                let own = live_units.get(key.as_str()).map(|(_, unit)| *unit);
                let mut held: Vec<&UnitState> = own.into_iter().collect();
                let runs = runs.into_iter().map(|(from, to, offset)| {
                    let at = units.partition_point(|unit| unit.end <= offset);
                    let unit = units.get(at)?;
                    held.push(unit);
                    let width = inline_width(unit.segments.as_deref()?);
                    Some(S13StayedRun {
                        from,
                        to,
                        at: offset.checked_sub(unit.end.checked_sub(width)?)?,
                        width,
                        paragraph: name(units, at)?,
                    })
                });
                let runs = runs.collect::<Option<_>>()?;
                let decided = source.fields_in_changes && {
                    let changes = shown(was);
                    !changes.is_empty()
                        && (held.iter()).all(|unit| shown(unit).is_disjoint(&changes))
                };
                Some(S13StayedUnits {
                    ordinal,
                    width,
                    runs,
                    joined_ahead: ahead
                        .is_some_and(|mark| !positions.holds(yrs::ID::new(first.client, mark))),
                    joined_behind: !positions.holds(mark),
                    went: width == 0 && gone_at(key.as_str(), was),
                    markers_only,
                    decided,
                })
            };
            let mut written_anew = BTreeSet::new();
            if let Some((mut spliced, stale)) = spliced_part(
                &source,
                index,
                seeded,
                &live,
                &by_key,
                load_xml,
                isolated,
                &breaks_told,
            ) {
                if !breaks_told.is_empty() {
                    let breaks::TellBreaks {
                        lines, hold_others, ..
                    } = std::mem::take(&mut line_breaks);
                    let units = [seeded_units, &live_units];
                    spliced.breaks = Some(docx_parse::serializer::S13ToldBreaks {
                        lines,
                        counted: breaks::beside_the_told(part, units, &breaks_told),
                    });
                    spliced.changed.extend(&hold_others);
                    spliced.changed.sort_unstable();
                    spliced.changed.dedup();
                    // One that ends a section whose settings changed too is more than its section.
                    let section_only = &mut spliced.section_only;
                    section_only.retain(|ordinal| !hold_others.contains(ordinal));
                    written_anew = hold_others;
                }
                let same_stories = part_stories(seeded, part)
                    .keys()
                    .eq(part_stories(&live, part).keys());
                // A line beside one that is gone can hold its words, and reads as before. Where a
                // field of the one that is gone stands in it instead of one of its own that reads
                // alike and holds other data, it is written from the model, without that data. The
                // first field of the line shows the data of the first one in the source, the second
                // that of the second, so each is compared with the one of its place. In a line that
                // is edited too, only what stands for one of its own that is gone counts.
                let held_a_field = |ordinal: &u32| {
                    let key = part.backed.get(ordinal).and_then(|keys| keys.first());
                    let unit = key.and_then(|key| seeded_units.get(key.as_str()));
                    let segments = unit.and_then(|(_, unit)| unit.segments.as_deref());
                    segments.is_none_or(holds_other_than_text)
                };
                let mut alike = BTreeMap::<u32, Vec<_>>::new();
                if like_fields
                    && spliced.removed.iter().any(held_a_field)
                    && let Some(xml) = load_xml()
                {
                    for like in docx_parse::serializer::like_ones_beside(xml, &spliced.removed) {
                        alike.entry(like[0][0].0.0).or_default().push(like);
                    }
                }
                let ends = (!alike.is_empty()).then(|| {
                    [seeded, &live].map(|states| -> HashMap<&str, Vec<u32>> {
                        let stories = part_stories(states, part).into_iter();
                        stories
                            .map(|(story, state)| (story.as_str(), line_ends(state)))
                            .collect()
                    })
                });
                // Where the fields a line was opened with stand now, as far as that can be told.
                let stand = |ordinal: &u32, undone: bool| -> Option<(&str, Vec<Option<u32>>)> {
                    let key = part.backed.get(ordinal)?.first()?;
                    let (story, was) = seeded_units.get(key.as_str())?;
                    let name: &str = story;
                    let opened = was.segments.as_deref()?;
                    let places = ends.as_ref()?[0].get(name)?;
                    let from = words_start(was, opened, places)?;
                    let positions =
                        positions.get_or_init(|| crate::provenance::UnitPositions::new(&txn));
                    let first = first_unit(name, places)?;
                    let fields = line_fields(opened).map(|place| {
                        let clock = first.clock.checked_add(from.checked_add(place)?)?;
                        positions.stands(name, yrs::ID::new(first.client, clock), undone)
                    });
                    Some((name, fields.collect()))
                };
                let took_over = |ordinal: &u32| -> Option<bool> {
                    let key = part.backed.get(ordinal)?.first()?;
                    let (story, now) = live_units.get(key.as_str())?;
                    let name: &str = story;
                    let ends = ends.as_ref()?[1].get(name)?;
                    let before = ends.partition_point(|before| *before < now.end);
                    let start = match before.checked_sub(1) {
                        Some(before) => ends[before].checked_add(1)?,
                        None => 0,
                    };
                    let line = start..now.end;
                    let place = |(of, field): (usize, usize), stand: &(&str, Vec<Option<u32>>)| {
                        let here = stand.0 == name && stand.1.len() == of;
                        let at = here.then(|| stand.1[field]).flatten();
                        at.filter(|at| line.contains(at))
                    };
                    let alike = alike.get(ordinal)?;
                    let held = || alike.iter().flat_map(|[held, _]| held);
                    let own = stand(ordinal, false)?;
                    if held().all(|((_, of, at), _)| place((*of, *at), &own).is_some()) {
                        return Some(false);
                    }
                    let opened = seeded_units.get(key.as_str())?.1.segments.as_deref()?;
                    // One that reads as it was opened holds no segments of its own.
                    let words = now.segments.as_deref().unwrap_or(opened);
                    let from = words_start(now, words, ends)?;
                    let live: Vec<u32> = line_fields(words).map(|at| from + at).collect();
                    let (_, of, _) = held().next()?.0;
                    (own.0 == name && own.1.len() == of && live.len() == of).then_some(())?;
                    // Whose field stands where: its data, and which one it is if the line's own.
                    let known = |undone: bool| {
                        let theirs: usize = alike.iter().map(|[_, theirs]| theirs.len()).sum();
                        let (mut lines, mut known) = (HashMap::new(), HashMap::new());
                        for ((line, of, at), data) in alike.iter().flatten().flatten() {
                            // An undo is followed for a few.
                            let own = line == ordinal;
                            let undone = undone && (own || theirs <= UNDONE_FIELDS);
                            let stands = lines.entry(*line);
                            let stands = stands.or_insert_with(|| stand(line, undone));
                            let place =
                                stands.as_ref().and_then(|stands| place((*of, *at), stands));
                            known.extend(place.map(|place| (place, (*data, own.then_some(*at)))));
                        }
                        known
                    };
                    let mut stands = known(false);
                    // Only where one stands that nobody knows, an undo can have brought it back.
                    if !held().all(|((.., at), _)| stands.contains_key(&live[*at])) {
                        stands = known(true);
                    }
                    let own: HashSet<usize> = stands.values().filter_map(|(_, own)| *own).collect();
                    let copied = spliced.changed.binary_search(ordinal).is_err();
                    Some(held().any(|((.., at), shown)| {
                        let Some((data, whose)) = stands.get(&live[*at]) else {
                            return false;
                        };
                        let replaced = whose.is_none() && !own.contains(at);
                        shown.is_some() && shown != data && (copied || replaced)
                    }))
                };
                let written = |ordinal: &u32| {
                    let at = spliced
                        .paragraphs
                        .binary_search_by_key(ordinal, |(at, _)| *at);
                    at.is_ok()
                };
                // Where a page or column break goes depends on the lines that are edited. A line
                // that holds one, or one the break behind the line before it leads, stays as it is.
                let beside_a_break = |ordinal: &u32| {
                    let key = part.backed.get(ordinal).and_then(|keys| keys.first());
                    let shows = [seeded_units, &live_units].iter().any(|units| {
                        let unit = key.and_then(|key| units.get(key.as_str()));
                        let segments = unit.and_then(|(_, unit)| unit.segments.as_deref());
                        segments.is_some_and(shows_break)
                    });
                    let paragraph = part
                        .occurrence(*ordinal)
                        .and_then(|occurrence| load_source()?.paragraph_xml(occurrence.tag.start));
                    shows || paragraph.is_none_or(holds_break)
                };
                let mut taken_over: HashSet<u32> = alike
                    .keys()
                    .copied()
                    .filter(|ordinal| written(ordinal) && !beside_a_break(ordinal))
                    .filter(|ordinal| took_over(ordinal) == Some(true))
                    .collect();
                // Where this session knows whose field stands in which line, it is written from the
                // model with what its fields held, unless that is what it holds in the source.
                told.retain(|(ordinal, _)| written(ordinal) && !beside_a_break(ordinal));
                if !told.is_empty() {
                    let xml = load_xml().unwrap_or_default();
                    docx_parse::serializer::with_other_field_data(xml, &mut told);
                }
                // Those whose fields are all of one other line, in its order.
                let fields_of: HashMap<u32, u32> = (told.iter())
                    .filter_map(|(ordinal, origins)| {
                        let (from, ..) = *origins.fields.first()?;
                        let mut ranks = (0..).zip(&origins.fields);
                        let all = ranks.all(|(rank, (of, at, _))| (*of, *at) == (from, rank));
                        all.then_some((*ordinal, from))
                    })
                    .collect();
                let told: HashSet<u32> = told.into_iter().map(|(ordinal, _)| ordinal).collect();
                taken_over.extend(&told);
                let edited = |ordinal: &&u32| spliced.changed.binary_search(ordinal).is_ok();
                let edited: HashSet<u32> = taken_over.iter().filter(edited).copied().collect();
                if !taken_over.is_empty() {
                    anew.extend(&told);
                    spliced.changed.extend(&taken_over);
                    spliced.changed.sort_unstable();
                    spliced.changed.dedup();
                }
                let anchors = spliced.inserted.iter().map(|anchor| anchor.position().0);
                // One joined with the line behind it that closes a section is written there, and what
                // stands beside it stays where it is.
                let removed = spliced.removed.iter().copied().filter(|ordinal| {
                    let next = part.backed.get(&(ordinal + 1));
                    let next = next.and_then(|keys| seeded_units.get(keys.first()?.as_str()));
                    !next.is_some_and(|(_, unit)| unit.closes_section)
                });
                let moved: Vec<u32> = anchors.chain(removed).collect();
                let tables = spliced.table_patches.iter().any(|table| !table.row_plan);
                if part.as_written
                    && (moved.is_empty() && !tables
                        || spots().is_some_and(|spots| spots.admits(moved, tables)))
                {
                    let inline_tail = ends_with_inline_tail(seeded, part);
                    let source_at = |ordinal| {
                        let Some(numbers) = numbers else {
                            let start = part.occurrence(ordinal)?.tag.start;
                            return Some((load_source()?, start));
                        };
                        let (source, occurrences) = load_numbered(numbers)?;
                        Some((source, occurrences.get(ordinal as usize)?.tag.start))
                    };
                    let source_paragraph = |ordinal| {
                        let (source, start) = source_at(ordinal)?;
                        source.paragraph_xml(start)
                    };
                    // A line that was joined with the one that closes its section keeps its source.
                    let front_of = |ordinal: u32| {
                        (!spliced.removed.is_empty()).then_some(())?;
                        let key = part.backed.get(&ordinal)?.first()?.as_str();
                        let &(story, was) = seeded_units.get(key)?;
                        let &(live_story, now) = live_units.get(key)?;
                        (story == live_story && was.closes_section).then_some(())?;
                        source.keeps_joined_ends().then_some(())?;
                        let gone = |key: &str| {
                            let ((of, ordinal), rank) = source.view_of(key)?;
                            let gone = spliced.removed.binary_search(&ordinal).is_ok();
                            ((of, rank) == (index, 0) && gone).then_some(ordinal)
                        };
                        let opened = seeded.get(story)?;
                        let units = &live.get(story)?.units;
                        let at = units.partition_point(|unit| unit.end < now.end);
                        let before = at.checked_sub(1).map(|before| units[before].end + 1);
                        let line = before.unwrap_or(0)..now.end;
                        let first = OnceCell::new();
                        let went = |unit: &UnitState, undone: bool| {
                            let first = first.get_or_init(|| first_unit(story, &line_ends(opened)));
                            let first = (*first)?;
                            let at = |clock| yrs::ID::new(first.client, clock);
                            let mark = first.clock.checked_add(unit.end)?;
                            let positions = positions
                                .get_or_init(|| crate::provenance::UnitPositions::new(&txn));
                            if positions.lives(at(mark))
                                || (undone && positions.stands(story, at(mark), true).is_some())
                            {
                                return Some(Went::Ahead);
                            }
                            let width = inline_width(unit.segments.as_deref()?);
                            let start = at(mark.checked_sub(width)?);
                            let left =
                                crate::provenance::stayed_units(positions, story, start, width)?;
                            Some(match left.iter().any(|(.., at)| line.contains(at)) {
                                true => Went::Behind,
                                false if left.is_empty() && !self.deleted_mark(at(mark)) => {
                                    Went::Untold
                                }
                                false => Went::Away,
                            })
                        };
                        JoinedFront::find(&opened.units, was, now, gone, went, source_paragraph)
                    };
                    // One that reads as it was opened takes what only the source of the one in front
                    // tells.
                    let gone = |ordinal: &u32| spliced.removed.binary_search(ordinal).is_ok();
                    let behind = spliced.removed.iter().map(|ordinal| ordinal + 1);
                    let took: Vec<u32> = behind
                        .filter(|ordinal| !gone(ordinal))
                        .filter(|ordinal| spliced.changed.binary_search(ordinal).is_err())
                        .filter(|&ordinal| front_of(ordinal).is_some_and(|front| front.held))
                        .collect();
                    spliced.changed.extend(took);
                    spliced.changed.sort_unstable();
                    let rewrite_loses_source_runs = |ordinals: &[u32], loses: fn(&str) -> bool| {
                        ordinals
                            .iter()
                            .any(|&ordinal| source_paragraph(ordinal).is_none_or(loses))
                    };
                    let mut part_provenance_net = 0;
                    let equal =
                        equal_output
                            .get(&index)
                            .into_iter()
                            .flatten()
                            .filter(|(ordinal, _)| {
                                !holds_spot(*ordinal)
                                    && spliced
                                        .paragraphs
                                        .binary_search_by_key(ordinal, |(at, _)| *at)
                                        .is_ok()
                            });
                    let mut equal_patches = Vec::new();
                    let every = part.holds_permission(load_xml);
                    let steady = spliced.inserted.is_empty() && spliced.removed.is_empty();
                    let gives_id = |occurrence: &ParagraphOccurrence| {
                        part.backed
                            .get(&occurrence.ordinal)
                            .and_then(|keys| by_key.get(keys.first()?.as_str()))
                            .and_then(|pilcrow| pilcrow.saved_id(Some(&source)))
                            .is_some_and(|(id, _)| occurrence.para_id.as_deref() != Some(&id))
                    };
                    let loose = OnceCell::new();
                    let loose_marks = || {
                        *loose.get_or_init(|| {
                            load_xml().is_none_or(|xml| {
                                holds_loose_marks(xml, &part_stories(&live, part))
                            })
                        })
                    };
                    // Where the model writes one of them, the save places no break that it moved.
                    let breaks = OnceCell::new();
                    let several_breaks_change = || {
                        *breaks.get_or_init(|| {
                            let shown = |ordinal| {
                                let key = part.backed.get(&ordinal)?.first()?;
                                let (_, now) = live_units.get(key.as_str())?;
                                now.segments.as_deref().map(shows_break)
                            };
                            let mut held = spliced.changed.iter().filter(|&&ordinal| {
                                source_paragraph(ordinal).is_none_or(holds_break)
                                    || shown(ordinal) == Some(true)
                            });
                            held.nth(1).is_some()
                        })
                    };
                    let known = OnceCell::new();
                    let only_text_changes = || {
                        *known.get_or_init(|| {
                            !part.occurrences.iter().any(gives_id) && !loose_marks()
                        })
                    };
                    // Whether a line holds a change that the document leaves out.
                    let hides = |ordinal: u32| {
                        let leaves_out = docx_parse::serializer::leaves_out;
                        part.holds_change(load_xml)
                            && source_paragraph(ordinal).is_some_and(|xml| {
                                let passages = part.holds_permission(load_xml);
                                leaves_out(xml, source.fields_in_changes, passages)
                            })
                    };
                    let name = |units: &[UnitState], at: usize| {
                        written_as(&source, index, &spliced, &by_key, units, at)
                    };
                    let stayed = spliced.changed.iter().chain(&spliced.removed);
                    let stayed = stayed.filter_map(|&ordinal| stayed_in(ordinal, &name, every));
                    let stayed: Vec<S13StayedUnits> = stayed.collect();
                    // A line that took in words of another one takes in what that one hides between
                    // them too, which no patch of its own source holds: not beside a passage, nor
                    // where its source holds what the model does not write.
                    let mut takes_in = HashSet::new();
                    for line in stayed.iter().filter(|_| !every) {
                        let others = line.runs.iter().filter_map(|run| match run.paragraph {
                            S13WrittenParagraph::Source(at) if at != line.ordinal => Some(at),
                            _ => None,
                        });
                        let others: Vec<u32> = others
                            .filter(|at| {
                                !rewrite_loses_source_runs(&[*at], deciding_loses_source_runs)
                            })
                            .collect();
                        if !others.is_empty() && hides(line.ordinal) {
                            takes_in.extend(others);
                        }
                    }
                    // The units of the edited lines that hide such a change, by where they stand now.
                    let hidden_units = || {
                        let first = first_unit("body", &line_ends(seeded.get("body")?))?;
                        let positions =
                            positions.get_or_init(|| crate::provenance::UnitPositions::new(&txn));
                        let units = |ordinal: u32| {
                            let key = part.backed.get(&ordinal)?.first()?.as_str();
                            let &(story, was) = seeded_units.get(key)?;
                            (story == "body").then_some(())?;
                            let width = inline_width(was.segments.as_deref()?);
                            let start = first.clock.checked_add(was.end)?.checked_sub(width)?;
                            let start = yrs::ID::new(first.client, start);
                            crate::provenance::stayed_units(positions, story, start, width)
                        };
                        let edited = spliced.changed.iter().chain(&spliced.removed);
                        let hidden = edited.copied().filter(|&ordinal| hides(ordinal));
                        let hidden = hidden.flat_map(|ordinal| {
                            let units = units(ordinal).unwrap_or_default().into_iter();
                            units.map(move |(.., at)| (at, ordinal))
                        });
                        let mut hidden: Vec<(u32, u32)> = hidden.collect();
                        hidden.sort_unstable();
                        Some(hidden)
                    };
                    // Whether a line that closes its section holds units of one that hides such a
                    // change, besides itself and `front`: Enter leaves that one its mark, and a join
                    // brings its words here.
                    let hidden = OnceCell::new();
                    let took_hidden = |own: u32, front: Option<u32>| {
                        let key = part.backed.get(&own)?.first()?.as_str();
                        let (_, was) = seeded_units.get(key)?;
                        let (story, now) = live_units.get(key)?;
                        (*story == "body" && was.closes_section).then_some(())?;
                        part.holds_change(load_xml).then_some(())?;
                        let hidden: &Option<Vec<_>> = hidden.get_or_init(hidden_units);
                        let units = &live.get(*story)?.units;
                        let at = units.partition_point(|unit| unit.end < now.end);
                        let from = at.checked_sub(1).map_or(0, |before| units[before].end + 1);
                        let hidden = hidden.as_ref()?;
                        let hidden = &hidden[hidden.partition_point(|(at, _)| *at < from)..];
                        let mut hidden = hidden.iter().take_while(|(at, _)| *at < now.end);
                        Some(hidden.any(|(_, of)| *of != own && Some(*of) != front))
                    };
                    // The numbers of the breaks that a line written from the source of `front` has to
                    // lose, where each that stands in it now is known: one put in front of it, one of
                    // that source in its place, or one that closes its own source and so this line. A
                    // page break that opens a line is a setting of its mark, which the joined line has
                    // from `front`, and is told only where the body holds another break.
                    let joined_breaks = |own: u32, front: &JoinedFront| -> Option<Vec<u32>> {
                        let breaks_of_line = docx_parse::serializer::breaks_of_line;
                        let (of_front, _) =
                            source_paragraph(front.ordinal).and_then(breaks_of_line)?;
                        let (of_own, _) = source_paragraph(own).and_then(breaks_of_line)?;
                        if of_front.is_empty() && of_own.is_empty() {
                            return (!written_anew.contains(&own)).then(Vec::new);
                        }
                        let key = part.backed.get(&own)?.first()?;
                        let (_, was) = seeded_units.get(key.as_str())?;
                        let (_, now) = live_units.get(key.as_str())?;
                        let segments = now.segments.as_deref()?;
                        let opening = [front.unit, *was].map(breaks::opens);
                        let Some(told) = &spliced.breaks else {
                            let known = [of_front.len(), of_own.len()] == opening.map(usize::from);
                            return (known && breaks::opens(now) == opening[0]).then(Vec::new);
                        };
                        let line = told.lines.iter().find(|(at, ..)| *at == own);
                        let (gone, new) = line.map_or((&[][..], &[][..]), |(_, gone, new)| {
                            (gone.as_slice(), new.as_slice())
                        });
                        let stand = plan.break_places.iter().flatten();
                        let stand = stand.filter(|(kind, line, _)| *kind != "opens" && line == key);
                        let stand = stand.map(|(kind, _, [at, ..])| (*kind == "page", *at));
                        let mut stand: Vec<(bool, u32)> = stand.collect();
                        for page in new {
                            stand.remove(stand.iter().position(|of| *of == (*page, 0))?);
                        }
                        let width = inline_width(segments);
                        let left = (0u32..).zip(&of_own).filter(|(number, _)| {
                            !gone.contains(number) && !(opening[1] && *number == 0)
                        });
                        let left: Vec<_> = left.map(|(_, of)| of).collect();
                        for of in left.into_iter().rev() {
                            let closes = of.closes && stand.pop()? == (of.page, width);
                            closes.then_some(())?;
                        }
                        let opens = breaks::opens(now).then_some((true, 0));
                        let mut stand = opens.into_iter().chain(stand).peekable();
                        // Where the place of one is not known, all have to be there.
                        if stand.clone().any(|(_, at)| at == u32::MAX) {
                            let kinds = of_front.iter().map(|of| of.page);
                            return stand.map(|(page, _)| page).eq(kinds).then(Vec::new);
                        }
                        let lost = (0u32..).zip(&of_front);
                        let lost =
                            lost.filter(|(_, of)| stand.next_if_eq(&(of.page, of.at)).is_none());
                        let lost: Vec<u32> = lost.map(|(number, _)| number).collect();
                        stand.next().is_none().then_some(lost)
                    };
                    // What is told of the breaks of the sources each such line is written from.
                    let (known_breaks, mut joined_told) =
                        (RefCell::new(HashMap::new()), Vec::new());
                    let other_fields = |ordinal: u32| told.contains(&ordinal);
                    // Why each such line cannot be written from the source of the one in front.
                    let mut front_refused = HashMap::new();
                    for (own, equal, front) in spliced
                        .changed
                        .iter()
                        .flat_map(|&ordinal| {
                            let front = front_of(ordinal).filter(|front| {
                                let breaks = joined_breaks(ordinal, front);
                                breaks.is_some_and(|lost| {
                                    known_breaks.borrow_mut().insert(ordinal, lost);
                                    took_hidden(ordinal, Some(front.ordinal)) != Some(true)
                                })
                            });
                            let front = front.map(|front| (ordinal, None, Some(front)));
                            let (first, last) = match front {
                                Some((.., Some(JoinedFront { first: true, .. }))) => (front, None),
                                front => (None, front),
                            };
                            first.into_iter().chain([(ordinal, None, None)]).chain(last)
                        })
                        .chain(equal.map(|(ordinal, proof)| (*ordinal, Some(proof), None)))
                    {
                        let patched = spliced.paragraph_patches.last();
                        if equal.is_none() && patched.is_some_and(|patch| patch.ordinal == own) {
                            continue;
                        }
                        let ordinal = front.as_ref().map_or(own, |front| front.ordinal);
                        // One that is edited too first gets the verdict it has without this.
                        if taken_over.contains(&own) && !edited.contains(&own) {
                            if equal.is_none() && front.is_none() {
                                spliced.legacy_paragraphs.push(LegacyParagraphV1 {
                                    detail: TAKEN_OVER.to_owned(),
                                    ..crate::paragraph_patch_plan::unproven_paragraph(ordinal)
                                });
                            }
                            continue;
                        }
                        let mut unavailable = || {
                            if equal.is_none() && front.is_none() {
                                spliced
                                    .legacy_paragraphs
                                    .push(crate::paragraph_patch_plan::unproven_paragraph(ordinal));
                            }
                        };
                        let Some(key) = part.backed.get(&own).and_then(|keys| keys.first()) else {
                            unavailable();
                            continue;
                        };
                        let Some((&(story, was), &(live_story, now))) = seeded_units
                            .get(key.as_str())
                            .zip(live_units.get(key.as_str()))
                        else {
                            unavailable();
                            continue;
                        };
                        let was = front.as_ref().map_or(was, |front| front.unit);
                        let recorded = provenance.has_records(key);
                        let checked = if equal.is_none() && recorded && front.is_none() {
                            let proof = provenance
                                .prove(self, &txn, live_story, key)
                                .filter(|_| story == live_story);
                            if proof.is_none() {
                                self.mark_provenance_key(&txn, key);
                            }
                            proof
                        } else {
                            None
                        };
                        if let Some(metadata) = &metadata {
                            metadata.prepare_patch_table_styles(story, &source);
                        }
                        let paragraph = || source_paragraph(ordinal);
                        let Some(seeded) = was.segments.as_deref() else {
                            unavailable();
                            continue;
                        };
                        let words = front.as_ref().map(|front| front.live.as_slice());
                        let Some(live) = words
                            .or(now.segments.as_deref())
                            .or_else(|| was.same_projection(now).then_some(seeded))
                        else {
                            unavailable();
                            continue;
                        };
                        // What a break ahead of it was or is now is told, and no edit of the line.
                        let told = breaks_told.contains(story)
                            && equal.is_none()
                            && [seeded, live]
                                .iter()
                                .any(|line| line.first().is_some_and(breaks::is_break));
                        let (was_behind, now_behind) = (
                            breaks::behind_breaks(seeded, &was.markers),
                            breaks::behind_breaks(live, &now.markers),
                        );
                        let (seeded, live) = if told {
                            (was_behind.0, now_behind.0)
                        } else {
                            (seeded, live)
                        };
                        let (was_markers, now_markers) = if told {
                            (&was_behind.1, &now_behind.1)
                        } else {
                            (&was.markers, &now.markers)
                        };
                        let checked = checked.filter(|_| !told);
                        // A line joined with an empty one reads as it did, whatever a patch of it
                        // could not write.
                        let unchanged = front.is_some()
                            && was_markers == now_markers
                            && reads_the_same(seeded, live);
                        let widths = (units_width(seeded), units_width(live));
                        let shown = (holds_unit(seeded) || holds_unit(live))
                            .then(|| (Shown::new(seeded), Shown::new(live)));
                        let (seeded, live) = shown.as_ref().map_or((seeded, live), |(was, now)| {
                            (was.segments.as_slice(), now.segments.as_slice())
                        });
                        let markers = shown.as_ref().map(|(seeded, live)| {
                            (seeded.markers(was_markers), live.markers(now_markers))
                        });
                        let numbers = shown.as_ref().map(|(seeded, live)| live.changed(seeded));
                        // The story's next paragraph may stand behind a table. One with marks the save
                        // counts is also written where a break in front moves.
                        let next_changes = || {
                            let last = spliced.paragraphs.last().map_or(0, |(last, _)| *last);
                            !steady
                                || several_breaks_change()
                                || (ordinal + 1..=last)
                                    .find_map(|at| {
                                        if spliced.changed.binary_search(&at).is_ok() {
                                            return Some(true);
                                        }
                                        let key = part.backed.get(&at)?.first()?;
                                        let (next, _) = seeded_units.get(key.as_str())?;
                                        (*next == story).then(|| {
                                            source_paragraph(at).is_none_or(
                                                docx_parse::serializer::holds_counted_marks,
                                            ) || live_units
                                                .get(key.as_str())
                                                .is_none_or(|(_, now)| !now.markers.is_empty())
                                        })
                                    })
                                    .unwrap_or_default()
                        };
                        let context = crate::paragraph_patch_plan::PatchContext {
                            ordinal,
                            package_depth: self.package_depth.get(),
                            session_key: key,
                            story,
                            metadata: metadata.as_deref(),
                            source_paragraph: Some(&paragraph),
                            source: Some(&source),
                            stale_inheritance: stale.iter().any(|cell| {
                                story
                                    .strip_prefix(cell.as_str())
                                    .is_some_and(|rest| rest.is_empty() || rest.starts_with(':'))
                            }),
                            seeded_markers: markers.as_ref().map_or(was_markers, |(was, _)| was),
                            live_markers: markers.as_ref().map_or(now_markers, |(_, now)| now),
                            page_numbers: numbers.as_deref().unwrap_or_default(),
                            checkboxes,
                            permissions: every,
                            loose_marks: Some(&loose_marks),
                            next_changes: Some(&next_changes),
                            tables_change: !spliced.table_patches.is_empty(),
                        };
                        // Such a line may keep only the letters that are left, not the same ones
                        // typed anew: what is not read stands between them.
                        let leaves_out = || hides(ordinal);
                        let same =
                            || crate::paragraph_patch_plan::unchanged_paragraph(ordinal, key);
                        let same = unchanged.then(|| (same(), false));
                        let recorded_patch = equal.or(checked.as_ref()).and_then(|proof| {
                            let proven = shown.as_ref().map(|(was, now)| was.proof(now, proof));
                            let proof = proven.as_ref().unwrap_or(proof);
                            crate::paragraph_patch_plan::diff_recorded_paragraph(
                                seeded,
                                live,
                                context,
                                proof,
                                || source_at(ordinal),
                            )
                            .ok()
                            .filter(|(patch, _)| {
                                crate::paragraph_patch_plan::agrees(patch, proof) || !leaves_out()
                            })
                            .filter(|(patch, _)| {
                                !inline_tail
                                    || patch.run_edits.is_empty()
                                    || !rewrite_loses_source_runs(
                                        &[ordinal],
                                        reformatting_loses_fields,
                                    )
                            })
                        });
                        if same_stories
                            && equal.is_none()
                            && front.is_none()
                            && !taken_over.contains(&ordinal)
                            && !written_anew.contains(&ordinal)
                            && formatting_alone(was, now)
                        {
                            spliced.format_only.push(ordinal);
                        }
                        let modelled = equal.is_none() && needs_model(ordinal);
                        let patch = match same.or(recorded_patch) {
                            // Such a line reads as when it was opened, and keeps its source.
                            Some((patch, _))
                                if equal.is_some()
                                    && (leaves_out()
                                        || patch.text_edits.is_empty()
                                            && patch.run_edits.is_empty()
                                            && patch.para_deltas.is_empty()) =>
                            {
                                continue;
                            }
                            Some((patch, used_base)) => {
                                part_provenance_net += u32::from(used_base && !modelled);
                                Ok(patch)
                            }
                            None if equal.is_some() => continue,
                            None => {
                                let by_text = crate::paragraph_patch_plan::diff_paragraph_v1(
                                    seeded, live, context,
                                );
                                // Its text alone may take a letter typed anew for the one replaced.
                                let unsure = match &by_text {
                                    Ok(patch) => {
                                        let holds = crate::paragraph_patch_plan::holds_simple_field;
                                        !patch.text_edits.is_empty()
                                            && (holds(seeded) || leaves_out())
                                    }
                                    Err(legacy) => {
                                        legacy.code == PatchErrorCode::AmbiguousAlignment
                                    }
                                };
                                let proof = || {
                                    let (first, _) = fill(story).filter(|(_, only)| !only)?;
                                    let mark = first.clock.checked_add(was.end)?;
                                    crate::provenance::positioned_edits(
                                        positions.get_or_init(|| {
                                            crate::provenance::UnitPositions::new(&txn)
                                        }),
                                        story,
                                        &by_key.get(key.as_str())?.map,
                                        yrs::ID::new(first.client, mark),
                                        widths,
                                    )
                                };
                                let stays = unsure && context.stays_with_the_part();
                                let proof =
                                    (unsure && story == live_story && (by_text.is_ok() || !stays))
                                        .then(proof)
                                        .flatten()
                                        .map(|proof| match shown.as_ref() {
                                            Some((was, now)) => was.proof(now, &proof),
                                            None => proof,
                                        });
                                use crate::paragraph_patch_plan as plan;
                                match (by_text, proof) {
                                    (Ok(patch), _) if !unsure => Ok(patch),
                                    // Its text decides where each unit it keeps stood there.
                                    (Ok(patch), Some(proof)) if plan::agrees(&patch, &proof) => {
                                        Ok(patch)
                                    }
                                    (by_text, Some(proof)) if !stays => {
                                        plan::diff_positioned_paragraph(
                                            seeded, live, context, &proof,
                                        )
                                        .and_then(|patch| {
                                            (plan::agrees(&patch, &proof) || !leaves_out())
                                                .then_some(patch)
                                                .ok_or_else(|| plan::unproven_paragraph(ordinal))
                                        })
                                        .map_err(|placed| by_text.err().unwrap_or(placed))
                                    }
                                    (by_text, _) => Err(by_text
                                        .err()
                                        .unwrap_or_else(|| plan::unproven_paragraph(ordinal))),
                                }
                            }
                        };
                        let patch = patch.and_then(|patch| {
                            let written = cfg!(target_family = "wasm")
                                || !checkboxes
                                || patch.control_text.is_none()
                                || source_at(ordinal).is_some_and(|(source, start)| {
                                    let depth = self.package_depth.get();
                                    source.patched(start, &patch, depth).is_some()
                                });
                            written.then_some(patch).ok_or_else(|| LegacyParagraphV1 {
                                ordinal,
                                code: PatchErrorCode::UnsupportedStructure,
                                detail: "sdt: the control cannot be set in place".to_owned(),
                                front: None,
                            })
                        });
                        // Its own source lacks the field characters of the line in front, and a
                        // suggestion which the document does not show, there or beside words that
                        // came from another line. The source of the one in front lacks such a
                        // suggestion of this line.
                        let lacks = || match &front {
                            Some(front) => !front.took && hides(own),
                            None => {
                                front_of(own)
                                    .is_some_and(|front| front.field || hides(front.ordinal))
                                    || took_hidden(own, None) == Some(true)
                            }
                        };
                        let patch = match patch {
                            Ok(_) if equal.is_none() && lacks() => Err(LegacyParagraphV1 {
                                ordinal,
                                code: PatchErrorCode::UnsupportedStructure,
                                detail: "field: joined with a line that holds what it lacks"
                                    .to_owned(),
                                front: None,
                            }),
                            patch => patch,
                        };
                        if front.is_some() {
                            // Fields of the line in front are its own there.
                            let own_fields = fields_of.get(&own) == Some(&ordinal)
                                || unchanged && !other_fields(own);
                            match patch {
                                Ok(_) if modelled && !unchanged => {}
                                Ok(patch) if own_fields || !edited.contains(&own) => {
                                    spliced.legacy_paragraphs.retain(|line| line.ordinal != own);
                                    spliced.paragraph_patches.push(ParagraphPatchV1 {
                                        ordinal: own,
                                        front: Some(ordinal),
                                        ..patch
                                    });
                                    let lost = known_breaks.borrow_mut().remove(&own);
                                    joined_told.extend(lost.map(|lost| (ordinal, lost)));
                                    if seeded_units
                                        .get(key.as_str())
                                        .is_some_and(|(_, was)| breaks::opens(was))
                                    {
                                        joined_told.push((own, vec![0]));
                                    }
                                }
                                Err(reason) if !edited.contains(&own) => {
                                    front_refused.insert(own, reason);
                                }
                                _ => {}
                            }
                            continue;
                        }
                        match patch {
                            Ok(_) if equal.is_none() && edited.contains(&ordinal) => {
                                spliced.legacy_paragraphs.push(LegacyParagraphV1 {
                                    detail: format!("{TAKEN_OVER}, edited"),
                                    ..crate::paragraph_patch_plan::unproven_paragraph(ordinal)
                                });
                            }
                            Ok(_) if written_anew.contains(&ordinal) => {
                                spliced.legacy_paragraphs.push(LegacyParagraphV1 {
                                    ordinal,
                                    code: PatchErrorCode::UnsupportedStructure,
                                    detail: "key:pageBreak".to_owned(),
                                    front: None,
                                });
                            }
                            Ok(_) if modelled => {
                                spliced
                                    .legacy_paragraphs
                                    .push(crate::paragraph_patch_plan::modelled_paragraph(ordinal));
                            }
                            Ok(_) if takes_in.contains(&ordinal) => {
                                spliced
                                    .legacy_paragraphs
                                    .push(crate::paragraph_patch_plan::unproven_paragraph(ordinal));
                            }
                            Ok(patch) => {
                                if equal.is_some() {
                                    equal_patches.push(patch);
                                } else {
                                    spliced.paragraph_patches.push(patch);
                                }
                            }
                            Err(legacy) if steady && only_text_changes() => {
                                spliced.legacy_paragraphs.push(
                                    crate::paragraph_patch_plan::beside_fields(
                                        seeded, live, legacy,
                                    ),
                                );
                            }
                            Err(legacy) => spliced.legacy_paragraphs.push(legacy),
                        }
                    }
                    if let Some(told) = &mut spliced.breaks {
                        for (ordinal, lost) in
                            joined_told.into_iter().filter(|(_, lost)| !lost.is_empty())
                        {
                            match told.lines.iter_mut().find(|(at, ..)| *at == ordinal) {
                                Some((_, gone, _)) => {
                                    gone.extend(lost);
                                    gone.sort_unstable();
                                    gone.dedup();
                                }
                                None => told.lines.push((ordinal, lost, Vec::new())),
                            }
                        }
                        told.lines.sort_unstable_by_key(|(at, ..)| *at);
                    }
                    // A line written for what its fields held keeps the reason its own edit gives.
                    spliced
                        .format_only
                        .retain(|ordinal| !told.contains(ordinal));
                    // A line that only got a format stays as it was opened where the writer takes no
                    // patch with the format and its words hold more than the model writes. The whole
                    // part has it, and is written for any refused line where it holds permission ranges.
                    let keeps_formats = || {
                        let depth = self.package_depth.get();
                        let patches = spliced.paragraph_patches.iter();
                        let patches: HashMap<u32, _> =
                            patches.map(|patch| (patch.ordinal, patch)).collect();
                        spliced.format_only.iter().all(|ordinal| {
                            let patch = patches.get(ordinal).copied();
                            !rewrite_loses_source_runs(&[*ordinal], holds_more_than_words)
                                || patch.is_some_and(|patch| {
                                    source_at(patch.front.unwrap_or(*ordinal)).is_some_and(
                                        |(source, start)| {
                                            source.patched(start, patch, depth).is_some()
                                        },
                                    )
                                })
                        })
                    };
                    let mut refused = spliced.legacy_paragraphs.iter();
                    let alone = refused.any(crate::paragraph_patch_plan::is_alone)
                        && !every
                        && keeps_formats();
                    for line in &mut spliced.legacy_paragraphs {
                        use crate::paragraph_patch_plan::{settle, writes_whole_part as whole};
                        settle(line, alone);
                        line.front = front_of(line.ordinal).map(|front| front.ordinal);
                        // Its own reason may write the whole part where that of the one in front
                        // does not.
                        if let Some(mut reason) = front_refused.remove(&line.ordinal) {
                            settle(&mut reason, alone);
                            if whole(line) && !whole(&reason) {
                                (line.code, line.detail) = (reason.code, reason.detail);
                            }
                        }
                    }
                    let legacy = spliced.legacy_paragraphs.iter_mut();
                    for legacy in legacy.filter(|legacy| told.contains(&legacy.ordinal)) {
                        if !legacy.detail.contains(TAKEN_OVER) {
                            legacy.detail = format!("{}, {TAKEN_OVER}", legacy.detail);
                        }
                    }
                    spliced.stayed = stayed;
                    let rewritten: Vec<u32> = spliced
                        .legacy_paragraphs
                        .iter()
                        .map(|legacy| legacy.ordinal)
                        .collect();
                    let reformatted: Vec<u32> = spliced
                        .paragraph_patches
                        .iter()
                        .filter(|patch| !patch.run_edits.is_empty())
                        .map(|patch| patch.ordinal)
                        .collect();
                    let formatting_alone = !spliced.changed.is_empty()
                        && spliced.format_only.len() == spliced.changed.len()
                        && spliced.inserted.is_empty()
                        && spliced.removed.is_empty()
                        && spliced.table_patches.is_empty();
                    let only_decided = spliced.format_only.is_empty()
                        && spliced
                            .legacy_paragraphs
                            .iter()
                            .all(|legacy| legacy.detail.starts_with("tc:"))
                        && spliced.paragraph_patches.iter().all(|patch| {
                            patch.run_edits.is_empty() && patch.para_deltas.is_empty()
                        });
                    // Behind the last line stands no other that could hold its break too.
                    let before_last = || -> Vec<u32> {
                        let others = spliced.paragraphs.iter().rev().skip(1);
                        others.map(|(ordinal, _)| *ordinal).collect()
                    };
                    let loses = if only_decided
                        && inline_tail
                        && rewrite_loses_source_runs(&rewritten, rewriting_loses_source_runs)
                        && !rewrite_loses_source_runs(&before_last(), holds_break)
                    {
                        deciding_loses_source_runs
                    } else {
                        rewriting_loses_source_runs
                    };
                    if formatting_alone
                        || !inline_tail
                        || (!rewrite_loses_source_runs(&rewritten, loses)
                            && !rewrite_loses_source_runs(&reformatted, reformatting_loses_fields))
                    {
                        for patch in equal_patches {
                            patched_equal.push(patch.ordinal);
                            spliced.changed.push(patch.ordinal);
                            spliced.paragraph_patches.push(patch);
                        }
                        if !patched_equal.is_empty() {
                            spliced.changed.sort_unstable();
                            spliced
                                .paragraph_patches
                                .sort_unstable_by_key(|patch| patch.ordinal);
                        }
                        *provenance_net += part_provenance_net;
                        plan.spliced_parts.push(spliced);
                    }
                } else {
                    let formatted: Vec<u32> = spliced
                        .changed
                        .iter()
                        .copied()
                        .filter(|ordinal| !spliced.section_only.contains(ordinal))
                        .collect();
                    let formatting = taken_over.is_empty()
                        && formatted.iter().all(|ordinal| {
                            part.backed
                                .get(ordinal)
                                .and_then(|keys| keys.first())
                                .is_some_and(|key| {
                                    seeded_units
                                        .get(key.as_str())
                                        .zip(live_units.get(key.as_str()))
                                        .is_some_and(|((_, was), (_, now))| {
                                            formatting_alone(was, now)
                                        })
                                })
                        });
                    if formatting && same_stories {
                        spliced.format_only = formatted;
                    }
                    if formatting
                        && same_stories
                        && !spliced.changed.is_empty()
                        && spliced.inserted.is_empty()
                        && spliced.removed.is_empty()
                        && spliced.table_patches.is_empty()
                        && (spliced.breaks.as_ref()).is_none_or(|told| told.lines.is_empty())
                    {
                        plan.whole_parts.push(spliced.clone());
                    }
                    if part.kind == SourceStoryKind::Body {
                        plan.section_spliced_parts.push(spliced);
                    }
                }
            }
            // One written for a field it holds is touched, even if it reads as it was opened.
            patched_equal.extend(anew);
            let patched: HashSet<u32> = patched_equal.iter().copied().collect();
            let holds = part.holds_change(load_xml);
            let name_of = |key: &str| {
                let saved = by_key.get(key)?.saved_id(Some(&source));
                Some(saved.map_or_else(|| format!("#{key}"), |(id, _)| id))
            };
            let held = holds.then(|| part.unwritten(load_source)).flatten();
            let unedited = held.into_iter().flatten().filter_map(|&ordinal| {
                let keys = part.backed.get(&ordinal)?;
                let key = keys.first().filter(|_| keys.len() == 1)?;
                let (story, was) = seeded_units.get(key.as_str())?;
                let (now_story, now) = live_units.get(key.as_str())?;
                // The tables ahead of a line belong to its unit, not to the line.
                let same = story == now_story && was.content_digest == now.content_digest;
                (same && !patched.contains(&ordinal) && stands(story)).then_some(())?;
                Some((ordinal, name_of(key)?))
            });
            let mut unedited: Vec<(u32, String)> = unedited.collect();
            crate::sort::sort(&mut unedited);
            if !unedited.is_empty() {
                plan.unedited_parts.push((part.path().to_owned(), unedited));
            }
            // An empty line that became a real one reads as it was opened, and its part is edited.
            let spliced = plan.spliced_parts.last();
            let spliced = spliced.filter(|spliced| spliced.part == part.path());
            let edited = spliced.is_some_and(SplicedPart::writes)
                || !patched_equal.is_empty()
                || stories_of(seeded, part) != stories_of(&live, part);
            if edited {
                let mut touched: Vec<u32> = part
                    .backed
                    .iter()
                    .filter(|(_, keys)| {
                        keys.iter().any(|key| {
                            seeded_units.get(key.as_str()).is_some_and(|(story, was)| {
                                live_units.get(key.as_str()).is_none_or(|(now_story, now)| {
                                    story != now_story
                                        || was.blocks != now.blocks
                                        || (was.digest != now.digest && !formatting_alone(was, now))
                                })
                            })
                        })
                    })
                    .map(|(ordinal, _)| *ordinal)
                    .collect();
                touched.extend(patched_equal);
                crate::sort::sort(&mut touched);
                touched.dedup();
                let lines = RefCell::new(S13EditedLines::default());
                let name = |units: &[UnitState], at: usize| {
                    let key = units.get(at)?.key.as_deref()?;
                    let id = name_of(key)?;
                    let mut lines = lines.borrow_mut();
                    if let Some(((part, ordinal), _)) = source.view_of(key) {
                        (part == index).then_some(())?;
                        if !lines.edited.iter().any(|(known, _)| *known == ordinal) {
                            lines.edited.push((ordinal, id));
                        }
                        return Some(S13WrittenParagraph::Source(ordinal));
                    }
                    let known = lines.made.iter().position(|made| *made == id);
                    let place = known.unwrap_or_else(|| {
                        lines.made.push(id);
                        lines.made.len() - 1
                    });
                    Some(S13WrittenParagraph::Inserted(u32::try_from(place).ok()?))
                };
                let mut stayed: Vec<S13StayedUnits> = Vec::new();
                // A line with a passage says which others stand in a paragraph with it.
                let every = holds && part.holds_permission(load_xml);
                // One of which only the formatting changed is written anew here too.
                let reformatted = part.backed.iter().filter(|_| holds);
                let reformatted = reformatted.filter_map(|(ordinal, keys)| {
                    let key = keys.first()?.as_str();
                    let ((_, was), (_, now)) = (seeded_units.get(key)?, live_units.get(key)?);
                    (was.digest != now.digest && formatting_alone(was, now)).then_some(*ordinal)
                });
                let written: BTreeSet<u32> = touched.iter().copied().chain(reformatted).collect();
                for ordinal in written {
                    let Some(units) = stayed_in(ordinal, &name, every) else {
                        continue;
                    };
                    // Its own paragraph takes what stood in it alone.
                    let own = part.backed.get(&ordinal).and_then(|keys| keys.first());
                    let own = own.and_then(|key| live_units.get(key.as_str()));
                    if let Some((_, unit)) = own {
                        name(std::slice::from_ref(*unit), 0);
                    }
                    stayed.push(units);
                }
                if !stayed.is_empty() {
                    let mut lines = lines.into_inner();
                    lines.stayed = stayed;
                    plan.edited_parts.push((part.path().to_owned(), lines));
                }
                plan.touched_parts.push((part.path().to_owned(), touched));
                continue;
            }
            let mut patches = Vec::new();
            for occurrence in &part.occurrences {
                ooxml_opc::progress::tick();
                let desired = match part.backed.get(&occurrence.ordinal) {
                    Some(views) => match views.iter().find_map(|key| by_key.get(key.as_str())) {
                        Some(pilcrow) => pilcrow.saved_id(Some(&source)).map(|(id, _)| id),
                        None => continue 'parts,
                    },
                    None => assignments
                        .get(&occurrence_owner(part, occurrence.ordinal))
                        .cloned(),
                };
                if let Some(desired) = desired
                    && occurrence.para_id.as_deref() != Some(desired.as_str())
                {
                    patches.push((occurrence.ordinal, desired));
                }
            }
            plan.patched_parts.push((part.path().to_owned(), patches));
        }
        plan.patched_parts
            .extend(unread.into_iter().map(|path| (path, Vec::new())));
        crate::sort::sort_by(&mut plan.touched_parts, &|left, right| left.0.cmp(&right.0));
        drop(live_units);
        drop(states_units);
        drop(states);
        drop(live);
        if self
            .source_index()
            .is_some_and(|current| Arc::ptr_eq(&source, &current))
        {
            self.save_story_states
                .lock()
                .unwrap()
                .retain_patch_segments(opened, opened_units);
        }
        if let Some(page_numbers) = page_numbers {
            *page_numbers = numbers;
        }
        plan
    }
}

/// The new page numbers of the body part.
#[derive(Default)]
struct NumberEdits {
    /// By source ordinal, for the paragraphs whose source holds each number in place.
    numbers: BTreeMap<u32, Vec<S13PageNumber>>,
    /// The same paragraphs by session key, as they were seeded but with the new numbers.
    units: HashMap<String, UnitState>,
    /// The session keys of the others.
    unplaced: HashSet<String>,
}

impl NumberEdits {
    fn read(source: &SourceIndex, seeded: &UnitIndex<'_>, live: &UnitIndex<'_>) -> Self {
        let mut edits = Self::default();
        let Some(part) = source.body_part() else {
            return edits;
        };
        let xml = OnceCell::new();
        for (&key, &(_, now)) in live.iter() {
            // A paragraph without segments has those it was seeded with.
            let Some(segments) = now.segments.as_deref() else {
                continue;
            };
            let Some((&(_, was), ((index, ordinal), _))) = seeded.get(key).zip(source.view_of(key))
            else {
                continue;
            };
            if was.same_projection(now) || !std::ptr::eq(part, &source.parts[index]) {
                continue;
            }
            let was_segments = was.segments.as_deref();
            let Some((numbers, renumbered)) =
                was_segments.and_then(|was| renumbered(was, segments))
            else {
                continue;
            };
            let placed = part
                .backed
                .get(&ordinal)
                .is_some_and(|keys| keys.len() == 1)
                && xml
                    .get_or_init(|| source.part_xml(part).map(ParagraphPatchSource::new))
                    .as_ref()
                    .zip(part.occurrence(ordinal))
                    .and_then(|(xml, occurrence)| xml.paragraph_xml(occurrence.tag.start))
                    .is_some_and(|paragraph| numbers_in_place(paragraph, &numbers).is_some());
            if !placed {
                edits.unplaced.insert(key.to_owned());
                continue;
            }
            let unit = with_numbers(was, renumbered, now, segments);
            edits.numbers.insert(ordinal, numbers);
            edits.units.insert(key.to_owned(), unit);
        }
        edits
    }

    fn plan(self, source: &SourceIndex) -> Option<S13PageNumbers> {
        let part = source.body_part()?;
        Some(S13PageNumbers {
            part: part.path().to_owned(),
            sha256: part.sha256.clone(),
            paragraphs: self.numbers.into_iter().collect(),
        })
    }

    /// `seeded` with the new numbers, a story that is `live` but for them as it is there.
    fn states(
        &self,
        seeded: &HashMap<String, Arc<StoryState>>,
        live: &HashMap<String, Arc<StoryState>>,
    ) -> HashMap<String, Arc<StoryState>> {
        let mut states = seeded.clone();
        for (story, state) in &mut states {
            let renumbered = |unit: &UnitState| self.units.get(unit.key.as_deref()?);
            if !state.units.iter().any(|unit| renumbered(unit).is_some()) {
                continue;
            }
            let units = state.units.iter();
            let units: Vec<_> = units
                .map(|unit| renumbered(unit).unwrap_or(unit).clone())
                .collect();
            let same = |now: &&Arc<StoryState>| {
                now.root == state.root
                    && now.comments == state.comments
                    && now.units.len() == units.len()
                    && now
                        .units
                        .iter()
                        .zip(&units)
                        .all(|(now, was)| was.same_projection(now))
            };
            *state = live.get(story).filter(same).cloned().unwrap_or_else(|| {
                Arc::new(StoryState {
                    root: state.root.clone(),
                    fingerprint: state.fingerprint,
                    comments: state.comments.clone(),
                    units,
                })
            });
        }
        states
    }
}

/// `was` with the segments `renumbered`, digested as `now` is where they are the same.
fn with_numbers(
    was: &UnitState,
    renumbered: Vec<crate::StorySegment>,
    now: &UnitState,
    segments: &[crate::StorySegment],
) -> UnitState {
    let without_section = |segments: &[crate::StorySegment]| -> Vec<Vec<u8>> {
        let mut entry = Vec::new();
        let sections = segments.iter().map(|segment| {
            let mut section = Vec::new();
            segment_canonical(segment, &mut entry, &mut section);
            section
        });
        sections.collect()
    };
    let mut projection = (*was.projection).clone();
    if was.markers == now.markers {
        let content = renumbered == segments;
        if content {
            projection.content_digest = now.content_digest;
            projection.line_digest = now.line_digest;
        }
        if was.blocks == now.blocks {
            if content {
                projection.digest = now.digest;
            }
            if content || without_section(&renumbered) == without_section(segments) {
                projection.section_digest = now.section_digest;
            }
        }
    }
    UnitState {
        projection: Arc::new(projection),
        segments: Some(renumbered),
        end: was.end,
    }
}

struct UnitIndex<'a> {
    by_key: HashMap<&'a str, (&'a str, &'a UnitState)>,
    unique: bool,
}

impl<'a> std::ops::Deref for UnitIndex<'a> {
    type Target = HashMap<&'a str, (&'a str, &'a UnitState)>;

    fn deref(&self) -> &Self::Target {
        &self.by_key
    }
}

fn units_by_key(states: &HashMap<String, Arc<StoryState>>) -> UnitIndex<'_> {
    let mut by_key = HashMap::new();
    let mut unique = true;
    for (story, state) in states {
        for unit in &state.units {
            if let Some(key) = unit.key.as_deref()
                && by_key.insert(key, (story.as_str(), unit)).is_some()
            {
                unique = false;
            }
        }
    }
    UnitIndex { by_key, unique }
}

/// The stories seeded from `part`, cells and content controls nested in them included.
fn part_stories<'a>(
    states: &'a HashMap<String, Arc<StoryState>>,
    part: &SourcePart,
) -> BTreeMap<&'a String, &'a StoryState> {
    states
        .iter()
        .filter(|(_, state)| part.holds_root(&state.root))
        .map(|(story, state)| (story, state.as_ref()))
        .collect()
}

/// Whether `story` is the story `outer` or one nested in it.
fn lies_in(story: &str, outer: &str) -> bool {
    story
        .strip_prefix(outer)
        .is_some_and(|rest| rest.is_empty() || rest.starts_with(':'))
}

/// The stories of the block content controls of `was` that `now` lacks or holds with other values.
fn changed_controls(
    was: &BTreeMap<&String, &StoryState>,
    now: &BTreeMap<&String, &StoryState>,
) -> Vec<String> {
    fn controls<'a>(
        stories: &BTreeMap<&String, &'a StoryState>,
    ) -> BTreeMap<&'a str, &'a serde_json::Value> {
        let units = stories.values().flat_map(|state| &state.units);
        let blocks = units.flat_map(|unit| &unit.block_content);
        blocks
            .filter(|block| block[0]["embed"] == "blockSdt")
            .filter_map(|block| Some((block[0]["payload"]["story"].as_str()?, block)))
            .collect()
    }
    let now = controls(now);
    let changed = controls(was)
        .into_iter()
        .filter(|(story, block)| now.get(story) != Some(block));
    changed.map(|(story, _)| story.to_owned()).collect()
}

/// Whether the paragraph `xml` holds the end of a comment's range without its reference, or the
/// reference without that end.
pub(crate) fn splits_comment(xml: &str) -> bool {
    let ids = |name| -> BTreeSet<&str> {
        xml.split(name)
            .skip(1)
            .filter_map(|rest| {
                let (_, id) = rest.split('>').next()?.split_once(":id")?;
                let id = id.trim_start().strip_prefix('=')?.trim_start();
                id.get(1..)?.split(['"', '\'']).next()
            })
            .collect()
    };
    ids("commentRangeEnd") != ids("commentReference")
}

/// Whether a comment, a permission or a page or column break stands in the part. A line written on
/// its own may leave such a mark twice or nowhere.
fn holds_loose_marks(xml: &str, live: &BTreeMap<&String, &StoryState>) -> bool {
    ["commentRange", "commentReference", "permStart", "permEnd"]
        .iter()
        .any(|mark| xml.contains(mark))
        || holds_break(xml)
        || live.values().any(|state| {
            !state.comments.is_empty()
                || state
                    .units
                    .iter()
                    .filter_map(|unit| unit.segments.as_deref())
                    .any(shows_break)
        })
}

/// Whether `segments` hold anything that is no text, table or break, as a field.
fn holds_other_than_text(segments: &[crate::StorySegment]) -> bool {
    segments.iter().any(|segment| {
        matches!(&segment.content, crate::SegmentContent::OtherEmbed { kind, .. }
            if !["table", "pageBreak", "columnBreak"].contains(&kind.as_str()))
    })
}

/// Whether a line joined with an empty one reads as it did. Its mark is that of the other one, and
/// has the formatting of the words it now stands right behind.
fn reads_the_same(was: &[crate::StorySegment], now: &[crate::StorySegment]) -> bool {
    let (Some((mark, words)), Some((now, live))) = (was.split_last(), now.split_last()) else {
        return false;
    };
    let taken = || {
        words
            .last()
            .is_some_and(|last| last.attributes == now.attributes)
    };
    let change = ["ins", "del"]
        .iter()
        .any(|key| now.attributes.contains_key(*key));
    words == live
        && mark.content == now.content
        && (mark.attributes == now.attributes || !change && taken())
}

/// Whether a page or column break stands in `segments`.
fn shows_break(segments: &[crate::StorySegment]) -> bool {
    segments.iter().any(breaks::is_break)
}

fn separator_paragraphs<'a>(
    part: &SourcePart,
    load_xml: impl FnOnce() -> Option<&'a str>,
) -> Option<Vec<u32>> {
    let note_name = match part.kind {
        SourceStoryKind::Footnote => "w:footnote",
        SourceStoryKind::Endnote => "w:endnote",
        _ => return Some(Vec::new()),
    };
    let xml = load_xml()?;
    let limits = docx_parse::xml::ParseLimits::default();
    let mut budget = docx_parse::xml::ParseBudget::new(&limits);
    let document = docx_parse::xml::parse_xml(xml.as_bytes(), part.path(), &mut budget).ok()?;
    let mut ordinals = Vec::new();
    for (index, note) in document.root()?.child_elements().enumerate() {
        if note.name != note_name
            || docx_parse::notes::parse_note_type(note.attribute(Some("w"), "type")) == "normal"
        {
            continue;
        }
        let span = docx_parse::serializer::element_span(xml, &[index as u32])?;
        ordinals.extend(
            part.occurrences
                .iter()
                .filter(|occurrence| span.contains(&occurrence.tag.start))
                .map(|occurrence| occurrence.ordinal),
        );
    }
    Some(ordinals)
}

#[derive(Default)]
struct RowSplices {
    transfer: Option<u32>,
    inserted: HashMap<String, SpliceAnchor>,
    removed: HashSet<String>,
    tables: Vec<S13TablePatch>,
    /// The source paragraphs of each table written anew, in writing order.
    walks: Vec<Vec<u32>>,
    /// The cell stories of every table whose rows, cells or table properties changed: their
    /// recorded style inheritance may no longer match the table.
    stale: HashSet<String>,
}

/// How a save writes the tables whose rows or cells changed.
#[derive(Clone, Copy, PartialEq)]
enum TableEdit {
    /// Patches the rows of simple tables that hold the same cells or lost some to a merge.
    Patch,
    /// Inserts and removes whole rows.
    Rows,
    /// As `Rows`, in nested tables too, and with rows a merge goes on below. It is only asked,
    /// never written.
    NestedRows,
    /// Writes each changed table anew and removes the deleted ones.
    Rewrite,
}

/// The stories a table or block content control embed holds, in order.
fn child_stories(block: &serde_json::Value) -> Option<Vec<&str>> {
    let payload = &block[0]["payload"];
    match block[0]["embed"].as_str()? {
        "table" => payload["rows"]
            .as_array()?
            .iter()
            .flat_map(|row| row["cells"].as_array().into_iter().flatten())
            .map(|cell| cell["story"].as_str())
            .collect(),
        "blockSdt" => Some(vec![payload["story"].as_str()?]),
        _ => None,
    }
}

/// The rows of a table's payload, and all else it holds.
fn table_rows(
    payload: &serde_json::Value,
) -> Option<(&[serde_json::Value], BTreeMap<&String, &serde_json::Value>)> {
    let payload = payload.as_object()?;
    let rest = payload.iter().filter(|(key, _)| *key != "rows").collect();
    Some((payload.get("rows")?.as_array()?, rest))
}

/// Whether a cell of the first of `rows` covers cells below the last one. Only a rewrite of the
/// table can remove those rows then, as the model does not hold the covered cells.
fn reaches_below(rows: &[serde_json::Value]) -> bool {
    let mut cells = rows[0]["cells"].as_array().into_iter().flatten();
    cells.any(|cell| {
        let span = cell["tcPr"]["rowspan"].as_f64();
        span.is_some_and(|span| span > rows.len() as f64)
    })
}

/// Collects the tables that were deleted from the unit `was` or changed in it.
fn admit_table_rewrites(
    was: &UnitState,
    now: &UnitState,
    (source, index): (&SourceIndex, usize),
    before: &BTreeMap<&String, &StoryState>,
    after: &BTreeMap<&String, &StoryState>,
    edits: &mut RowSplices,
) -> Option<()> {
    fn remove(
        block: &serde_json::Value,
        before: &BTreeMap<&String, &StoryState>,
        after: &BTreeMap<&String, &StoryState>,
        removed: &mut HashSet<String>,
    ) -> Option<()> {
        for story in child_stories(block)? {
            let story = story.to_owned();
            if after.contains_key(&story) {
                continue;
            }
            let state = before.get(&story)?;
            removed.insert(story).then_some(())?;
            for block in state.units.iter().flat_map(|unit| &unit.block_content) {
                remove(block, before, after, removed)?;
            }
        }
        Some(())
    }
    /// Lists the source paragraphs under `block` and the stories the source lacks.
    fn walk<'a>(
        block: &'a serde_json::Value,
        (source, index): (&SourceIndex, usize),
        before: &BTreeMap<&String, &StoryState>,
        after: &BTreeMap<&String, &'a StoryState>,
        visited: &mut HashSet<&'a str>,
        entries: &mut Vec<Result<u32, &'a str>>,
    ) -> Option<()> {
        for story in child_stories(block)? {
            visited.insert(story).then_some(())?;
            let key = story.to_owned();
            if !before.contains_key(&key) {
                entries.push(Err(story));
                continue;
            }
            for unit in &after.get(&key)?.units {
                for block in &unit.block_content {
                    walk(block, (source, index), before, after, visited, entries)?;
                }
                if let Some(((part, ordinal), 0)) =
                    unit.key.as_deref().and_then(|key| source.view_of(key))
                {
                    (part == index).then_some(())?;
                    entries.push(Ok(ordinal));
                }
            }
        }
        Some(())
    }
    if was.blocks == now.blocks {
        return Some(());
    }
    let mut live = now.block_content.iter().peekable();
    for old in &was.block_content {
        let stories = child_stories(old)?;
        let new = live.next_if(|new| {
            new[0]["embed"] == old[0]["embed"]
                && child_stories(new)
                    .is_some_and(|live| live.iter().any(|story| stories.contains(story)))
        });
        if new == Some(old) {
            continue;
        }
        if old[0]["embed"] != "table"
            || new.is_none() && (stories.iter()).any(|story| after.contains_key(&story.to_string()))
            || new.is_some_and(|new| old[1] != new[1])
        {
            return None;
        }
        let ordinal = stories.iter().find_map(|story| {
            (before.get(&story.to_string())?.units.iter()).find_map(|unit| {
                match source.view_of(unit.key.as_deref()?)? {
                    ((part, ordinal), 0) if part == index => Some(ordinal),
                    _ => None,
                }
            })
        })?;
        remove(old, before, after, &mut edits.removed)?;
        edits
            .stale
            .extend(stories.iter().map(|story| (*story).to_owned()));
        if let Some(new) = new {
            let mut entries = Vec::new();
            let origin = (source, index);
            walk(
                new,
                origin,
                before,
                after,
                &mut HashSet::new(),
                &mut entries,
            )?;
            for (at, entry) in entries.iter().enumerate() {
                let Err(story) = entry else {
                    continue;
                };
                let previous = entries[..at].iter().rev().flatten().next();
                let anchor = match previous {
                    Some(ordinal) => SpliceAnchor::After(*ordinal),
                    None => SpliceAnchor::Before(*entries[at..].iter().flatten().next()?),
                };
                edits.inserted.insert((*story).to_owned(), anchor);
            }
            edits
                .stale
                .extend(child_stories(new)?.into_iter().map(str::to_owned));
            edits
                .walks
                .push(entries.into_iter().filter_map(Result::ok).collect());
        }
        edits.tables.push(S13TablePatch {
            ordinal,
            before: old[0]["payload"].clone(),
            after: new.map_or(serde_json::Value::Null, |new| new[0]["payload"].clone()),
            whole: false,
            row_plan: false,
        });
    }
    live.next().is_none().then_some(())
}

fn simple_table_payload(
    payload: &serde_json::Value,
    stories: &BTreeMap<&String, &StoryState>,
) -> bool {
    let Some(rows) = payload["rows"].as_array().filter(|rows| !rows.is_empty()) else {
        return false;
    };
    let columns = rows[0]["cells"].as_array().map_or(0, Vec::len);
    columns > 0
        && rows.iter().all(|row| {
            let tr_pr = &row["trPr"];
            let offsets = [tr_pr, &tr_pr["_originalFormatting"]].iter().any(|attrs| {
                ["gridBefore", "gridAfter"]
                    .iter()
                    .any(|key| attrs.get(*key).is_some_and(|value| !value.is_null()))
            });
            !offsets
                && row["cells"].as_array().is_some_and(|cells| {
                    cells.len() == columns
                        && cells.iter().all(|cell| {
                            let tc_pr = &cell["tcPr"];
                            let merged =
                                [tc_pr, &tc_pr["_originalFormatting"]].iter().any(|attrs| {
                                    attrs.get("vMerge").is_some_and(|value| !value.is_null())
                                        || ["colspan", "rowspan", "gridSpan"].iter().any(|key| {
                                            attrs
                                                .get(*key)
                                                .and_then(serde_json::Value::as_f64)
                                                .is_some_and(|value| value > 1.0)
                                        })
                                });
                            !merged
                                && cell["story"].as_str().is_some_and(|story| {
                                    stories.get(&story.to_owned()).is_some_and(|state| {
                                        state.units.iter().all(|unit| !unit.has_blocks())
                                    })
                                })
                        })
                })
        })
}

/// `simple_table_payload` without the merged and offset exclusions: the shape a
/// merge may produce from a simple table, never a shape it may start from.
fn shaped_table_payload(
    payload: &serde_json::Value,
    stories: &BTreeMap<&String, &StoryState>,
) -> bool {
    let Some(rows) = payload["rows"].as_array().filter(|rows| !rows.is_empty()) else {
        return false;
    };
    rows.iter().all(|row| {
        row["cells"].as_array().is_some_and(|cells| {
            !cells.is_empty()
                && cells.iter().all(|cell| {
                    cell["story"].as_str().is_some_and(|story| {
                        stories
                            .get(&story.to_owned())
                            .is_some_and(|state| state.units.iter().all(|unit| !unit.has_blocks()))
                    })
                })
        })
    })
}

/// Where a removed paragraph went, as its units in the shared document tell.
#[derive(Clone, Copy, PartialEq, Eq)]
enum Went {
    /// Its mark is there and closes the line in front of it, which holds what is left of it.
    Ahead,
    /// What is left of its words stands in the line behind it.
    Behind,
    /// What is left of it stands elsewhere, or it was deleted as a whole.
    Away,
    /// Its mark and its words are gone.
    Untold,
}

/// The removed paragraph that went into a line that closes a section, and what the line holds now as
/// that one would: with its identity and without the section's end.
struct JoinedFront<'u> {
    ordinal: u32,
    unit: &'u UnitState,
    live: Vec<crate::StorySegment>,
    /// Whether the line is written from the source of this one rather than its own where both can
    /// be: where words of this one are left, or none stood in either, or `held`.
    first: bool,
    /// Whether the source of this one holds `field`, or something where the document shows nothing.
    held: bool,
    /// Whether the source of this one holds a part of a field, which the line lacks without it.
    field: bool,
    /// Whether the line took the settings of this one. Where both had the same, nothing tells a line
    /// joined with it from one whose mark went with an accepted change.
    took: bool,
}

impl<'u> JoinedFront<'u> {
    /// Of the units of `opened` that `gone` names, that stood right in front of `was`, which closes
    /// a section, and that `went` into `now`, the first one with words left there, else the first
    /// one: a joined line is that one. Where no words are left, the line has its settings, or it
    /// held what nothing else tells.
    fn find<'x>(
        opened: &'u [UnitState],
        was: &UnitState,
        now: &UnitState,
        gone: impl Fn(&str) -> Option<u32>,
        went: impl Fn(&UnitState, bool) -> Option<Went>,
        source: impl Fn(u32) -> Option<&'x str>,
    ) -> Option<Self> {
        fn mark(unit: &UnitState) -> Option<&crate::ParagraphProperties> {
            match &unit.segments.as_deref()?.last()?.content {
                crate::SegmentContent::Pilcrow(mark) => Some(mark),
                _ => None,
            }
        }
        fn settings(unit: &UnitState) -> Option<impl Iterator<Item = (&String, &yrs::Any)>> {
            let values = mark(unit)?.values.iter();
            Some(values.filter(|(key, _)| !crate::ops::section_or_identity(key)))
        }
        fn words(unit: &UnitState) -> impl Iterator<Item = char> {
            let segments = unit.segments.iter().flatten();
            segments.flat_map(|segment| match &segment.content {
                crate::SegmentContent::Text(text) => text.chars(),
                _ => "".chars(),
            })
        }
        let held = |ordinal: u32, unit: &UnitState| {
            let xml = source(ordinal)?;
            let field = docx_parse::serializer::holds_part_of_a_field(xml);
            let held = field || (!unit.inline && docx_parse::serializer::holds_content(xml));
            Some((held, field))
        };
        (now.closes_section && !was.has_blocks()).then_some(())?;
        // One that reads as it was opened holds no segments of its own.
        let now = if was.same_projection(now) { was } else { now };
        crate::ops::same_section(&mark(was)?.values, &mark(now)?.values).then_some(())?;
        let same = |one: &UnitState, other: &UnitState| {
            settings(one)
                .zip(settings(other))
                .is_some_and(|(one, other)| one.eq(other))
        };
        // An undo brings words back as new units.
        let leads = |unit: &UnitState| {
            let mut all = words(now);
            words(unit).next().is_some()
                && words(unit).all(|letter| all.next() == Some(letter))
                && !words(was).eq(words(now))
        };
        let at = opened.iter().position(|unit| unit.key == was.key)?;
        let mut front: Option<(bool, u32, &UnitState)> = None;
        for unit in opened[..at].iter().rev() {
            let Some(ordinal) = unit.key.as_deref().and_then(&gone) else {
                break;
            };
            let (here, words_left) = match went(unit, false) {
                Some(Went::Ahead) => break,
                Some(Went::Behind) => (true, true),
                // Words that stand there again say more than that the line was deleted once.
                _ if leads(unit) => (true, true),
                Some(Went::Away) => (false, false),
                _ if same(unit, now) && !same(was, now) => (true, false),
                None => (false, false),
                // A joined line has the settings of this one, until somebody changes them.
                Some(Went::Untold) => {
                    let told = same(unit, now) || !same(was, now);
                    let here =
                        told && held(ordinal, unit)?.0 && went(unit, true) == Some(Went::Untold);
                    (here, false)
                }
            };
            if here && front.is_none_or(|(left, ..)| words_left || !left) {
                front = Some((words_left, ordinal, unit));
            }
            if unit.has_blocks() {
                break;
            }
        }
        let (words_left, ordinal, unit) = front?;
        let empty = || words(unit).next().is_none() && !was.inline;
        let (held, field) = held(ordinal, unit)?;
        let first = words_left || held || empty();
        let took = same(unit, now) && !same(was, now);
        let mut live = now.segments.clone()?;
        let crate::SegmentContent::Pilcrow(end) = &mut live.last_mut()?.content else {
            return None;
        };
        let own = mark(unit)?;
        end.para_id = own.para_id.clone();
        end.values
            .retain(|key, _| !crate::ops::section_or_identity(key));
        let identity = own
            .values
            .iter()
            .filter(|(key, _)| crate::is_identity_key(key));
        end.values
            .extend(identity.map(|(key, value)| (key.clone(), value.clone())));
        Some(Self {
            ordinal,
            unit,
            live,
            first,
            held,
            field,
            took,
        })
    }
}

/// Whether the blocks in front of `was`, a paragraph that closes a section, stand in front of a new
/// one of `live` that comes before `is`, what is left of it: a split gives them to its first part.
fn blocks_went_ahead(
    old: &[UnitState],
    live: &[UnitState],
    was: &UnitState,
    is: &UnitState,
) -> bool {
    (was.closes_section || is.closes_section)
        && was.has_blocks()
        && !is.has_blocks()
        && live
            .iter()
            .position(|unit| unit.key == is.key)
            .is_some_and(|at| {
                live[..at]
                    .iter()
                    .rev()
                    .take_while(|unit| old.iter().all(|other| other.key != unit.key))
                    .any(|unit| unit.blocks == was.blocks)
            })
}

fn admit_row_splices(
    was: &UnitState,
    now: &UnitState,
    origin: (&SourceIndex, usize, TableEdit),
    before: &BTreeMap<&String, &StoryState>,
    after: &BTreeMap<&String, &StoryState>,
    edits: &mut RowSplices,
    simple_table: impl Fn(u32) -> bool,
) -> Option<()> {
    let (source, index, edit) = origin;
    let patch_tables = edit == TableEdit::Patch;
    if was.blocks == now.blocks {
        return Some(());
    }
    if was.block_content.len() != now.block_content.len() {
        return None;
    }
    fn cells(row: &serde_json::Value) -> Option<Vec<&str>> {
        row.get("cells")?
            .as_array()?
            .iter()
            .map(|cell| cell.get("story")?.as_str())
            .collect()
    }
    let unit_tables_plain = was.block_content.iter().all(|other| {
        other[0]["embed"] != "table" || simple_table_payload(&other[0]["payload"], before)
    });
    for (was, now) in was.block_content.iter().zip(&now.block_content) {
        if was == now {
            continue;
        }
        if was[0]["embed"] != "table" || now[0]["embed"] != "table" || was[1] != now[1] {
            return None;
        }
        let (old_rows, old_payload) = table_rows(&was[0]["payload"])?;
        let (new_rows, new_payload) = table_rows(&now[0]["payload"])?;
        let old_keys = old_rows.iter().map(cells).collect::<Option<Vec<_>>>()?;
        let new_keys = new_rows.iter().map(cells).collect::<Option<Vec<_>>>()?;
        edits.stale.extend(
            old_keys
                .iter()
                .chain(&new_keys)
                .flatten()
                .map(|story| (*story).to_owned()),
        );
        let simple = patch_tables
            && old_keys == new_keys
            && simple_table_payload(&was[0]["payload"], before)
            && simple_table_payload(&now[0]["payload"], after)
            && old_keys.iter().flatten().any(|story| {
                before.get(&story.to_string()).is_some_and(|state| {
                    state.units.iter().any(|unit| {
                        unit.key
                            .as_deref()
                            .and_then(|key| source.view_of(key))
                            .is_some_and(|((part, ordinal), _)| {
                                part == index && simple_table(ordinal)
                            })
                    })
                })
            });
        let row_ordinals = |stories: &[&str]| -> Option<Vec<u32>> {
            let mut ordinals = Vec::new();
            for story in stories {
                for unit in &before.get(&story.to_string())?.units {
                    let Some(key) = unit.key.as_deref() else {
                        continue;
                    };
                    if let Some(((part_index, ordinal), 0)) = source.view_of(key) {
                        if part_index != index {
                            return None;
                        }
                        ordinals.push(ordinal);
                    } else if unit.inline || unit.has_blocks() {
                        return None;
                    }
                }
            }
            ordinals.sort_unstable();
            (!ordinals.is_empty()).then_some(ordinals)
        };
        let merged = patch_tables
            && unit_tables_plain
            && old_payload == new_payload
            && old_keys.len() == new_keys.len()
            && old_keys.iter().zip(&new_keys).all(|(old, new)| {
                !new.is_empty()
                    && new.iter().all(|story| old.contains(story))
                    && new.windows(2).all(|pair| {
                        old.iter().position(|story| story == &pair[0])
                            < old.iter().position(|story| story == &pair[1])
                    })
            })
            && simple_table_payload(&was[0]["payload"], before)
            && shaped_table_payload(&now[0]["payload"], after);
        if simple || merged {
            for story in old_keys.iter().flatten() {
                if !new_keys.iter().flatten().any(|kept| kept == story) {
                    edits.removed.insert((*story).to_owned());
                }
            }
            let ordinals = row_ordinals(&old_keys.iter().flatten().copied().collect::<Vec<_>>())?;
            edits.tables.push(S13TablePatch {
                ordinal: *ordinals.first()?,
                before: was[0]["payload"].clone(),
                after: now[0]["payload"].clone(),
                whole: false,
                row_plan: false,
            });
            continue;
        }
        if patch_tables || old_payload != new_payload {
            return None;
        }
        // A row without cells is covered by merges that start in the row above and goes with it.
        fn with_covered(rows: &[serde_json::Value]) -> Option<Vec<&[serde_json::Value]>> {
            rows.chunk_by(|_, row| cells(row).is_some_and(|cells| cells.is_empty()))
                .map(|rows| (!cells(&rows[0])?.is_empty()).then_some(rows))
                .collect()
        }
        let old_rows = with_covered(old_rows)?;
        let new_rows = with_covered(new_rows)?;
        let old_keys: Vec<_> = old_keys.into_iter().filter(|key| !key.is_empty()).collect();
        let new_keys: Vec<_> = new_keys.into_iter().filter(|key| !key.is_empty()).collect();
        let old_map: HashMap<&str, usize> = old_keys
            .iter()
            .enumerate()
            .map(|(at, stories)| (stories[0], at))
            .collect();
        let new_map: HashMap<&str, usize> = new_keys
            .iter()
            .enumerate()
            .map(|(at, stories)| (stories[0], at))
            .collect();
        if old_map.len() != old_rows.len() || new_map.len() != new_rows.len() {
            return None;
        }
        let kept_old: Vec<&str> = old_keys
            .iter()
            .map(|stories| stories[0])
            .filter(|key| new_map.contains_key(key))
            .collect();
        let kept_new: Vec<&str> = new_keys
            .iter()
            .map(|stories| stories[0])
            .filter(|key| old_map.contains_key(key))
            .collect();
        if kept_old.is_empty() || kept_old != kept_new {
            return None;
        }
        for (at, stories) in old_keys.iter().enumerate() {
            if let Some(&new_at) = new_map.get(stories[0]) {
                if old_rows[at] != new_rows[new_at] {
                    return None;
                }
            } else {
                if edit != TableEdit::NestedRows && reaches_below(old_rows[at]) {
                    return None;
                }
                for story in stories {
                    if after.contains_key(&story.to_string())
                        || !edits.removed.insert((*story).to_owned())
                    {
                        return None;
                    }
                }
            }
        }
        for (at, stories) in new_keys.iter().enumerate() {
            if old_map.contains_key(stories[0]) {
                continue;
            }
            if new_rows[at].len() > 1 {
                return None;
            }
            let anchor = if let Some(previous) = new_keys[..at]
                .iter()
                .rev()
                .find(|stories| old_map.contains_key(stories[0]))
            {
                SpliceAnchor::After(*row_ordinals(previous)?.last()?)
            } else {
                let next = new_keys[at + 1..]
                    .iter()
                    .find(|stories| old_map.contains_key(stories[0]))?;
                SpliceAnchor::Before(*row_ordinals(next)?.first()?)
            };
            for story in stories {
                if before.contains_key(&story.to_string())
                    || !after.contains_key(&story.to_string())
                    || edits.inserted.insert((*story).to_owned(), anchor).is_some()
                {
                    return None;
                }
            }
        }
    }
    Some(())
}

fn plain_cell_segment(run: &crate::StorySegment) -> bool {
    use crate::SegmentContent::{OtherEmbed, Pilcrow, Text};
    use yrs::Any::{Bool, Map, Null, Number, String};
    let text = |v: Option<&Any>| matches!(v, Some(String(_)));
    let num = |v: Option<&Any>| matches!(v, Some(Number(n)) if n.is_finite());
    let texts = |v: &Any, keys: &[&str]| match v {
        Map(m) => m
            .iter()
            .all(|(k, v)| keys.contains(&k.as_str()) && text(Some(v))),
        _ => false,
    };
    let fonts = |v: &Any| {
        let keys = [
            "ascii",
            "hAnsi",
            "eastAsia",
            "cs",
            "eastAsiaTheme",
            "csTheme",
        ];
        texts(v, &keys) && matches!(v, Map(m) if m.contains_key("ascii") && m.contains_key("hAnsi"))
    };
    run.attributes.iter().all(|(k, v)| match (k.as_str(), v) {
        ("bold" | "italic", Bool(true)) => true,
        ("underline", Map(m)) => m.len() == 1 && text(m.get("style")),
        ("highlight", Map(m)) => m.len() == 1 && text(m.get("color")),
        ("fontFamily", v) => fonts(v),
        ("fontSize", Map(m)) => {
            num(m.get("size")) && m.len() == 1 + usize::from(num(m.get("sizeCs")))
        }
        ("textColor", Map(m)) => matches!(
            (m.len(), m.get("rgb"), m.get("themeColor")),
            (2, Some(String(_)), Some(Null)) | (2, Some(Null), Some(String(_)))
        ),
        _ => false,
    }) && match &run.content {
        Text(s) => crate::ops::text::validate_text(s).is_ok(),
        OtherEmbed { kind, payload } => (kind == "tab" || kind == "break") && payload.is_empty(),
        Pilcrow(p) => p.values.iter().all(|(k, v)| match k.as_str() {
            "pStyle" | "alignment" | "lineSpacingRule" => matches!(v, String(_)),
            "hangingIndent" | "beforeAutospacing" | "afterAutospacing" | "widowControl"
            | "snapToGrid" => matches!(v, Bool(_)),
            "spaceBefore" | "spaceAfter" | "spaceBeforeLines" | "spaceAfterLines"
            | "lineSpacing" | "indentLeft" | "indentRight" | "indentFirstLine" => num(Some(v)),
            "defaultTextFormatting" => matches!(v, Map(m) if m.iter().all(|(k, v)| {
                match k.as_str() {
                    "fontFamily" => fonts(v),
                    "fontSize" | "fontSizeCs" => num(Some(v)),
                    "language" => texts(v, &["latin", "eastAsia", "bidi"]),
                    _ => false,
                }
            })),
            "_originalFormatting" => matches!(v, Map(m) if m.iter().all(|(k, v)| {
                k != "pStyle" && p.values.get(if k == "styleId" { "pStyle" } else { k }) == Some(v)
            })),
            _ => false,
        }),
    }
}

/// `source.parts[index]` as a part a save can splice: one whose stories still hold, in order
/// and each with the block embeds it was seeded with, the paragraphs seeded from it that they
/// hold, each the only view of its source paragraph. A removed source paragraph held no block
/// embeds except for a table that now leads its successor, and a paragraph the source lacks
/// holds none and sits next to a source paragraph of its story with no block embed between
/// them, unless it is an empty editor-only one.
fn spliced_part<'a>(
    source: &SourceIndex,
    index: usize,
    seeded: &HashMap<String, Arc<StoryState>>,
    live: &HashMap<String, Arc<StoryState>>,
    by_key: &HashMap<&str, &Pilcrow>,
    load_xml: impl Fn() -> Option<&'a str>,
    isolated: Option<&EditingDoc>,
    breaks_told: &BTreeSet<&str>,
) -> Option<(SplicedPart, HashSet<String>)> {
    let plan = |edit| {
        spliced_part_with(
            edit,
            source,
            index,
            seeded,
            live,
            by_key,
            &load_xml,
            isolated,
            breaks_told,
        )
    };
    let placed = [TableEdit::Patch, TableEdit::Rows]
        .into_iter()
        .find_map(plan);
    placed.or_else(|| {
        let mut rewritten = plan(TableEdit::Rewrite)?;
        let tables = &mut rewritten.0.table_patches;
        // Where nested tables only gain or lose rows, a save that cannot place them is refused: the
        // whole part would drop section settings the model does not hold.
        let row_plan = plan(TableEdit::NestedRows).is_some();
        let refused = row_plan && tables.iter().any(is_nested);
        for table in tables {
            table.whole = !refused;
            table.row_plan = row_plan;
        }
        Some(rewritten)
    })
}

/// Whether the table stands in a cell of another one.
fn is_nested(table: &S13TablePatch) -> bool {
    use crate::structured::source::cell_table;
    table.before["rows"][0]["cells"][0]["story"]
        .as_str()
        .and_then(cell_table)
        .and_then(|table| table.rsplit_once(":t"))
        .is_some_and(|(story, _)| cell_table(story).is_some())
}

#[allow(clippy::too_many_arguments)]
fn spliced_part_with<'a>(
    edit: TableEdit,
    source: &SourceIndex,
    index: usize,
    seeded: &HashMap<String, Arc<StoryState>>,
    live: &HashMap<String, Arc<StoryState>>,
    by_key: &HashMap<&str, &Pilcrow>,
    load_xml: impl Fn() -> Option<&'a str>,
    isolated: Option<&EditingDoc>,
    breaks_told: &BTreeSet<&str>,
) -> Option<(SplicedPart, HashSet<String>)> {
    let part = &source.parts[index];
    if part.kind == SourceStoryKind::Comment || part.backed.values().any(|views| views.len() != 1) {
        return None;
    }
    let before = part_stories(seeded, part);
    let after = part_stories(live, part);
    let simple_table = |ordinal| source.simple_table(index, ordinal, &load_xml);
    let transfer = |old: &[UnitState], live: &[UnitState], was: &UnitState, is: &UnitState| {
        let table = &is.block_content[0];
        (old.len() == live.len() + 1 && table[0]["embed"] == "table").then_some(())?;
        let payload = &table[0]["payload"];
        let view = |u: &UnitState| source.view_of(u.key.as_deref()?);
        let ((origin, successor), rank) = view(was)?;
        let removed = successor.checked_sub(1)?;
        let mut range = part.body_tables.iter().find(|r| r.end == removed)?.clone();
        part.table_checks.0.binary_search(&range.start).ok()?;
        let at = live.iter().position(|u| u.key == is.key)?;
        let p = &old[at];
        if (origin, rank) != (index, 0)
            || view(p)? != ((index, removed), 0)
            || !p.single_leading_block
            || p.block_content != is.block_content
            || !shaped_table_payload(payload, &before)
            || live.iter().enumerate().any(|(i, u)| {
                u.key != old[i + usize::from(i >= at)].key
                    || i != at && (u.key == is.key || u.block_content.contains(table))
            })
        {
            return None;
        }
        for row in payload["rows"].as_array()? {
            for cell in row["cells"].as_array()? {
                let key = cell["story"].as_str()?.to_owned();
                let state = after.get(&key)?;
                state.same_projection(before.get(&key)?).then_some(())?;
                for unit in split_tail(&state.units).0 {
                    (view(unit)? == ((index, range.next()?), 0)).then_some(())?;
                }
            }
        }
        range.is_empty().then_some(removed)
    };
    let mut rows = RowSplices::default();
    for (story, seed) in &before {
        let Some(now) = after.get(story) else {
            continue;
        };
        for (was, is) in unit_matches::row_splice_units(&seed.units, &now.units) {
            if is.single_leading_block
                && was.block_content.is_empty()
                && (!(was.closes_section || is.closes_section) || !source.keeps_joined_ends())
                && *story == "body"
            {
                (seed.root == now.root && seed.comments == now.comments).then_some(())?;
                rows.transfer = Some(transfer(&seed.units, &now.units, was, is)?);
                continue;
            }
            // Joined with the paragraph before it, one that closes a section has its blocks.
            if (blocks_went_ahead(&seed.units, &now.units, was, is)
                || blocks_went_ahead(&now.units, &seed.units, is, was))
                && source.keeps_joined_ends()
            {
                continue;
            }
            if edit == TableEdit::Rewrite {
                admit_table_rewrites(was, is, (source, index), &before, &after, &mut rows)?;
                continue;
            }
            // A row splice goes by the outermost row, so a nested table is written anew instead.
            if edit == TableEdit::Rows
                && was.blocks != is.blocks
                && crate::structured::source::cell_table(story).is_some()
            {
                return None;
            }
            admit_row_splices(
                was,
                is,
                (source, index, edit),
                &before,
                &after,
                &mut rows,
                simple_table,
            )?;
        }
    }
    let rewrite = !rows.tables.is_empty() && edit == TableEdit::Rewrite;
    if edit != TableEdit::Patch
        && rows.tables.is_empty()
        && rows.inserted.is_empty()
        && rows.removed.is_empty()
    {
        return None;
    }
    let seeded_by_key: HashMap<&str, &UnitState> = before
        .values()
        .flat_map(|state| state.units.iter())
        .filter_map(|unit| unit.key.as_deref().map(|key| (key, unit)))
        .collect();
    let seeded_story_by_key: HashMap<&str, &str> = before
        .iter()
        .flat_map(|(story, state)| {
            state
                .units
                .iter()
                .filter_map(move |unit| unit.key.as_deref().map(|key| (key, story.as_str())))
        })
        .collect();
    let live_keys: HashSet<&str> = after
        .values()
        .flat_map(|state| state.units.iter())
        .filter_map(|unit| unit.key.as_deref())
        .collect();
    let synthetic = |key: &str| by_key.get(key).is_some_and(|pilcrow| pilcrow.synthetic);
    let replaces = |key: &str| by_key.get(key).is_some_and(|pilcrow| pilcrow.replaces);
    let mut paragraphs = Vec::new();
    let mut changed = Vec::new();
    let mut section_only = Vec::new();
    let mut inserted = Vec::new();
    let mut removed = Vec::new();
    let mut replaced = Vec::new();
    let mut only_cells = true;
    let mut new_keys = HashSet::new();
    for (story, seed) in &before {
        let Some(now) = after.get(story) else {
            if !rows.removed.contains(story.as_str()) {
                return None;
            }
            for unit in &seed.units {
                if unit.has_blocks() && !rewrite {
                    return None;
                }
                let key = unit.key.as_deref()?;
                if live_keys.contains(key) {
                    continue;
                }
                match source.view_of(key) {
                    Some(((part_index, ordinal), 0)) if part_index == index => {
                        removed.push(ordinal)
                    }
                    None if synthetic(key) && !unit.inline => {}
                    _ => return None,
                }
            }
            continue;
        };
        let (was_units, was_tail) = split_tail(&seed.units);
        let (is_units, is_tail) = split_tail(&now.units);
        let breaks_told = breaks_told.contains(story.as_str());
        // Breaks that are told and nothing else behind the last line are of a line before.
        let tail = |tail: &&UnitState| !(breaks_told && tail.holds_breaks_alone());
        let (was_tail, is_tail) = (was_tail.filter(tail), is_tail.filter(tail));
        match (was_tail, is_tail) {
            (None, None) => {}
            (Some(was), Some(is))
                if was.content_digest == is.content_digest
                    && (!is.inline || was.digest == is.digest) => {}
            _ => return None,
        }
        let was_keys: HashMap<&str, &UnitState> = was_units
            .iter()
            .map(|unit| Some((unit.key.as_deref()?, unit)))
            .collect::<Option<_>>()?;
        let is_keys: HashSet<&str> = is_units
            .iter()
            .map(|unit| unit.key.as_deref())
            .collect::<Option<_>>()?;
        if was_tail.is_some_and(|tail| tail.inline)
            && (was_keys.len() != is_keys.len()
                || was_keys.keys().any(|key| !is_keys.contains(key)))
        {
            return None;
        }
        fn kept<'u>(units: &'u [UnitState], keep: impl Fn(&str) -> bool) -> Vec<&'u str> {
            units
                .iter()
                .filter_map(|unit| unit.key.as_deref())
                .filter(|key| keep(key))
                .collect()
        }
        if kept(was_units, |key| is_keys.contains(key))
            != kept(is_units, |key| was_keys.contains_key(key))
        {
            return None;
        }
        let blocks_passed_on = |was: &UnitState| {
            is_units.iter().any(|is| {
                let old = is.key.as_deref().and_then(|key| was_keys.get(key));
                is.blocks == was.blocks
                    && old.is_some_and(|old| blocks_went_ahead(is_units, was_units, is, old))
            }) && source.keeps_joined_ends()
        };
        for was in was_units {
            let key = was.key.as_deref()?;
            if is_keys.contains(key) {
                continue;
            }
            match source.view_of(key) {
                Some(((i, ordinal), 0))
                    if i == index
                        && (!was.has_blocks()
                            || rows.transfer == Some(ordinal)
                            || blocks_passed_on(was)) =>
                {
                    removed.push(ordinal);
                }
                None if !was.inline && !was.has_blocks() => {}
                _ => return None,
            }
        }
        let mut anchor = None;
        let mut pending = 0usize;
        let mut split = None;
        // The next unit of each one that the seed holds too, with no other blocks before it.
        let mut known = vec![None; is_units.len()];
        for at in (1..is_units.len()).rev() {
            let next = &is_units[at];
            let was = was_keys.get(next.key.as_deref()?).copied();
            let past = known[at].filter(|_| !next.has_blocks());
            known[at - 1] = was.map(|was| (next, was)).or(past);
        }
        for (at, is) in is_units.iter().enumerate() {
            let key = is.key.as_deref()?;
            if is.has_blocks() {
                anchor = None;
                if pending > 0 {
                    return None;
                }
            }
            let Some(was) = was_keys.get(key) else {
                // Only a table patch moves a source paragraph between cells; a row splice
                // would leave it in the row it came from.
                if (rewrite || !is.has_blocks())
                    && !rows.tables.is_empty()
                    && rows.stale.contains(story.as_str())
                    && let Some(((part_index, ordinal), 0)) = source.view_of(key)
                    && part_index == index
                    && seeded_story_by_key
                        .get(key)
                        .is_some_and(|origin| !after.keys().any(|story| story.as_str() == *origin))
                {
                    let origin = seeded_by_key.get(key)?;
                    paragraphs.push((ordinal, key.to_owned()));
                    if origin.content_digest != is.content_digest {
                        changed.push(ordinal);
                        if origin.section_digest == is.section_digest {
                            section_only.push(ordinal);
                        }
                    }
                    inserted.extend(std::iter::repeat_n(SpliceAnchor::Before(ordinal), pending));
                    pending = 0;
                    anchor = Some(ordinal);
                    continue;
                }
                // A splice leaves the bookmarks around a removed line where they stood.
                if source.view_of(key).is_some() || replaces(key) {
                    return None;
                }
                // The first part of a paragraph that closes a section, split since. It and the new
                // paragraphs behind it go right in front of the rest, which kept the key, and
                // behind whatever stands there, unless that is a table of the rest itself.
                let rest = known[at].filter(|(rest, _)| {
                    let whole = rest.key.as_deref().unwrap_or_default();
                    let split = key.strip_prefix(whole);
                    is.has_blocks() || split.is_some_and(|new| new.starts_with('~'))
                });
                if is.has_blocks()
                    && !rest.is_some_and(|(rest, was)| {
                        blocks_went_ahead(was_units, is_units, was, rest)
                            && source.keeps_section_ends()
                    })
                {
                    return None;
                }
                if synthetic(key) && !is.inline {
                    continue;
                }
                only_cells &= !is.has_blocks()
                    && !key.is_empty()
                    && new_keys.insert(key)
                    && is.segments.is_some();
                for run in is.segments.iter().flatten() {
                    only_cells &= plain_cell_segment(run);
                }
                if let Some((rest, _)) = rest
                    && !rest.has_blocks()
                    && let Some(((part_index, ordinal), 0)) = source.view_of(rest.key.as_deref()?)
                    && part_index == index
                {
                    split = Some(ordinal);
                }
                match (split, anchor) {
                    (Some(ordinal), _) => inserted.push(SpliceAnchor::Before(ordinal)),
                    (None, Some(ordinal)) => inserted.push(SpliceAnchor::After(ordinal)),
                    (None, None) => pending += 1,
                }
                continue;
            };
            split = None;
            let same = if breaks_told {
                was.line_digest == is.line_digest
            } else {
                was.content_digest == is.content_digest
            };
            match source.view_of(key) {
                Some(((part_index, ordinal), 0)) if part_index == index => {
                    paragraphs.push((ordinal, key.to_owned()));
                    if !same {
                        changed.push(ordinal);
                        if was.section_digest == is.section_digest {
                            section_only.push(ordinal);
                        }
                    }
                    inserted.extend(std::iter::repeat_n(SpliceAnchor::Before(ordinal), pending));
                    pending = 0;
                    anchor = Some(ordinal);
                }
                None if was.has_blocks()
                    && !was.inline
                    && !source.seeded.contains_key(key)
                    && was.blocks == is.blocks =>
                {
                    let ordinal = last_block_paragraph(was, &before, source, index)?;
                    if !synthetic(key) || is.inline {
                        inserted.push(SpliceAnchor::After(ordinal));
                    }
                    anchor = Some(ordinal);
                }
                None if same && synthetic(key) => {
                    if is.has_blocks() && was.blocks == is.blocks {
                        anchor = last_block_paragraph(is, &before, source, index);
                    }
                }
                _ => return None,
            }
        }
        only_cells &= (pending > 0 && now.comments.is_empty()) || seed.same_projection(now);
        if pending > 0 {
            let ((_, ordinal), _) = source.view_of(was_units.first()?.key.as_deref()?)?;
            crate::structured::source::cell_table(story)?;
            if !part.table_checks.1
                || part.roots.len() != 1
                || was_units.len() != 1
                || pending != is_units.len()
                || !part.body_tables.iter().any(|span| span.contains(&ordinal))
            {
                return None;
            }
            replaced.push((ordinal, is_units[0].key.clone()?));
            inserted.extend(std::iter::repeat_n(
                SpliceAnchor::After(ordinal),
                pending - 1,
            ));
        }
    }
    for (story, now) in &after {
        if before.contains_key(story) {
            continue;
        }
        let anchor = *rows.inserted.get(story.as_str())?;
        for unit in &now.units {
            let key = unit.key.as_deref()?;
            if unit.has_blocks() || source.view_of(key).is_some() {
                return None;
            }
            if !synthetic(key) || unit.inline {
                inserted.push(anchor);
            }
        }
    }
    if paragraphs.len() + removed.len() != part.backed.len() {
        return None;
    }
    if let Some(deleted) = rows.transfer {
        (removed == [deleted] && changed.is_empty() && inserted.is_empty()).then_some(())?;
    } else if !replaced.is_empty() {
        (only_cells && changed.is_empty() && removed.len() == replaced.len()).then_some(())?;
        let body = before.get(part.roots.first()?)?;
        for block in body.units.iter().flat_map(|unit| &unit.block_content) {
            simple_table_payload(&block[0]["payload"], &before).then_some(())?;
        }
    }
    if rows.transfer.is_some() || !replaced.is_empty() {
        let d = isolated.filter(|d| rows.stale.is_empty() && d.section_margins_json() == "{}")?;
        (d.final_section_properties() == d.source_metadata()?.read().final_section).then_some(())?;
        for (ordinal, key) in &paragraphs {
            let saved = by_key.get(key.as_str())?.saved_id(Some(source));
            (saved.map(|(id, _)| id) == part.occurrence(*ordinal)?.para_id).then_some(())?;
        }
    }
    paragraphs.extend(
        separator_paragraphs(part, load_xml)?
            .into_iter()
            .map(|ordinal| (ordinal, occurrence_owner(part, ordinal))),
    );
    paragraphs.sort_unstable();
    changed.sort_unstable();
    removed.sort_unstable();
    replaced.sort_unstable();
    // The walk of an outer table covers those nested in it.
    rows.walks.sort_by_key(Vec::len);
    let mut order = HashMap::new();
    for walk in &rows.walks {
        let first = walk.iter().min().copied().unwrap_or_default();
        order.extend(walk.iter().enumerate().map(|(at, o)| (*o, (first, at))));
    }
    crate::sort::sort_by_key(&mut inserted, &|anchor: &SpliceAnchor| {
        let (ordinal, after) = anchor.position();
        (order.get(&ordinal).copied().unwrap_or((ordinal, 0)), after)
    });
    Some((
        SplicedPart {
            part: part.path().to_owned(),
            sha256: part.sha256.clone(),
            paragraphs,
            changed,
            section_only,
            inserted,
            removed,
            replaced,
            paragraph_patches: Vec::new(),
            legacy_paragraphs: Vec::new(),
            table_patches: rows.tables,
            format_only: Vec::new(),
            stayed: Vec::new(),
            breaks: None,
        },
        rows.stale,
    ))
}

/// How many units of `segments` stand in the line of their paragraph: all but the tables, controls
/// and breaks ahead of it.
fn inline_width(segments: &[crate::StorySegment]) -> u32 {
    let ahead = segments.iter().take_while(|segment| {
        matches!(&segment.content, crate::SegmentContent::OtherEmbed { kind, .. }
            if matches!(kind.as_str(), "table" | "blockSdt" | "pageBreak" | "columnBreak"))
    });
    units_width(&segments[ahead.count()..])
}

/// What the marks of a document's lines carry.
struct LivingMarks<'a> {
    /// The source IDs.
    sources: HashSet<&'a str>,
    /// The changes they stand in, read as the list of changes reads them.
    changes: HashSet<(String, String, String)>,
}

impl<'a> LivingMarks<'a> {
    fn read<T: ReadTxn>(txn: &T, lines: impl Iterator<Item = &'a Pilcrow>) -> Self {
        let mut living = Self {
            sources: HashSet::new(),
            changes: HashSet::new(),
        };
        for line in lines {
            living.sources.extend(line.source.as_deref());
            let changes = [crate::PPR_INS, crate::PPR_DEL].map(|kind| line.map.get(txn, kind));
            living
                .changes
                .extend(changes.iter().filter_map(|change| match change {
                    Some(Out::Any(change)) => crate::queries::revision_parts(change),
                    _ => None,
                }));
        }
        living
    }
}

/// The number, author and date of each change the mark of `unit` stands in; `None` where one was
/// not read.
fn changes_of_mark(unit: &UnitState) -> Option<HashSet<(String, String, String)>> {
    let crate::SegmentContent::Pilcrow(line) = &unit.segments.as_ref()?.last()?.content else {
        return None;
    };
    let changes = [crate::PPR_INS, crate::PPR_DEL].into_iter();
    let changes = changes.filter_map(|kind| line.values.get(kind));
    changes.map(crate::queries::revision_parts).collect()
}

/// Names the paragraph of `units` at an index as the writer finds it.
type NameParagraph<'a> = dyn Fn(&[UnitState], usize) -> Option<S13WrittenParagraph> + 'a;

/// The paragraph a save of `spliced` writes for the unit of `units` at `at`.
fn written_as(
    source: &SourceIndex,
    index: usize,
    spliced: &SplicedPart,
    by_key: &HashMap<&str, &Pilcrow>,
    units: &[UnitState],
    at: usize,
) -> Option<S13WrittenParagraph> {
    let unit = units.get(at)?;
    let ordinal = |unit: &UnitState| match source.view_of(unit.key.as_deref()?)? {
        ((part, ordinal), 0) => (part == index).then_some(ordinal),
        _ => None,
    };
    let made = |unit: &UnitState| {
        let key = unit.key.as_deref();
        key.is_some_and(|key| source.view_of(key).is_none())
    };
    if !made(unit) {
        let ordinal = ordinal(unit)?;
        let written = spliced
            .paragraphs
            .binary_search_by_key(&ordinal, |(at, _)| *at);
        written.ok()?;
        return Some(S13WrittenParagraph::Source(ordinal));
    }
    let ahead = units[..at].iter().rposition(|unit| !made(unit));
    let from = ahead.map_or(0, |ahead| ahead + 1);
    // The first part of a paragraph that closes a section goes right in front of the rest, and what
    // is new behind it too.
    let parted = units[at..]
        .iter()
        .find(|unit| !made(unit) || unit.has_blocks());
    let parted = parted
        .filter(|rest| !made(rest) && !rest.has_blocks())
        .and_then(|rest| {
            let whole = rest.key.as_deref()?;
            let part = |unit: &UnitState| {
                let key = unit.key.as_deref().and_then(|key| key.strip_prefix(whole));
                key.is_some_and(|new| new.starts_with('~'))
            };
            let first = units[from..=at].iter().position(part)?;
            Some((from + first, ordinal(rest)?))
        });
    let (from, anchor) = match (parted, ahead) {
        (Some((first, rest)), _) => (first, SpliceAnchor::Before(rest)),
        (None, Some(ahead)) => (from, SpliceAnchor::After(ordinal(&units[ahead])?)),
        (None, None) => {
            let next = units[at..].iter().find(|unit| !made(unit))?;
            (from, SpliceAnchor::Before(ordinal(next)?))
        }
    };
    let between = &units[from..at];
    if unit.has_blocks() || between.iter().any(|unit| unit.has_blocks()) {
        return None;
    }
    let synthetic = |unit: &UnitState| {
        let pilcrow = unit.key.as_deref().and_then(|key| by_key.get(key));
        !unit.inline && pilcrow.is_some_and(|pilcrow| pilcrow.synthetic)
    };
    let nth = between.iter().filter(|unit| !synthetic(unit)).count();
    let first = spliced.inserted.iter().position(|other| *other == anchor)?;
    (spliced.inserted.get(first + nth) == Some(&anchor)).then_some(())?;
    let inserted = u32::try_from(first + nth).ok()?;
    Some(S13WrittenParagraph::Inserted(inserted))
}

fn last_block_paragraph(
    unit: &UnitState,
    stories: &BTreeMap<&String, &StoryState>,
    source: &SourceIndex,
    index: usize,
) -> Option<u32> {
    fn visit(
        unit: &UnitState,
        stories: &BTreeMap<&String, &StoryState>,
        source: &SourceIndex,
        index: usize,
        visited: &mut HashSet<String>,
        ordinals: &mut Vec<u32>,
    ) -> Option<()> {
        for block in &unit.block_content {
            for story in child_stories(block)? {
                if !visited.insert(story.to_owned()) {
                    return None;
                }
                for child in &stories.get(&story.to_owned())?.units {
                    if let Some(key) = child.key.as_deref()
                        && let Some(((part, ordinal), 0)) = source.view_of(key)
                    {
                        if part != index {
                            return None;
                        }
                        ordinals.push(ordinal);
                    }
                    visit(child, stories, source, index, visited, ordinals)?;
                }
            }
        }
        Some(())
    }
    let mut ordinals = Vec::new();
    visit(
        unit,
        stories,
        source,
        index,
        &mut HashSet::new(),
        &mut ordinals,
    )?;
    ordinals.into_iter().max()
}

fn find_tag_end(tag: &str) -> Option<usize> {
    if matches!(tag.as_bytes().get(1), Some(b'!' | b'?')) {
        return tag.find('>');
    }
    let mut quote = None;
    for (offset, byte) in tag.bytes().enumerate().skip(1) {
        match (quote, byte) {
            (None, b'\'' | b'"') => quote = Some(byte),
            (Some(current), byte) if current == byte => quote = None,
            (None, b'>') => return Some(offset),
            _ => {}
        }
    }
    None
}

/// Whether a run formatting patch of `xml`, one source paragraph, would drop field characters:
/// the patch writer flattens a field nested in another field's result and field characters
/// inside a hyperlink, as in a table of contents entry.
fn reformatting_loses_fields(xml: &str) -> bool {
    let mut hyperlinks = 0usize;
    let mut fields = 0usize;
    let mut tags = xml.match_indices('<').map(|(start, _)| start).peekable();
    while let Some(start) = tags.next() {
        let tag = &xml[start..tags.peek().copied().unwrap_or(xml.len())];
        let tag = &tag[1..find_tag_end(tag).unwrap_or(tag.len())];
        let closing = tag.starts_with('/');
        let name = tag
            .trim_start_matches('/')
            .split(|c: char| c.is_whitespace() || c == '/')
            .next()
            .unwrap_or_default();
        match name.rsplit_once(':').map_or(name, |(_, local)| local) {
            "hyperlink" if !tag.ends_with('/') => {
                if closing {
                    hyperlinks = hyperlinks.saturating_sub(1)
                } else {
                    hyperlinks += 1
                }
            }
            "fldChar" if !closing => {
                if hyperlinks > 0 {
                    return true;
                }
                if tag.contains("\"begin\"") {
                    fields += 1;
                    if fields > 1 {
                        return true;
                    }
                } else if tag.contains("\"end\"") {
                    fields = fields.saturating_sub(1);
                }
            }
            _ => {}
        }
    }
    false
}

/// Whether rewriting `xml`, one source paragraph, from the model would lose run content the
/// model does not round-trip: alternate content with its fallback, a page or column break (also
/// one inside a tracked insertion), a bookmark or permission anchor inside a hyperlink, a
/// field nested in another field's result, or a hyperlink holding field characters. A part where
/// such a paragraph would be rewritten from the model (a legacy paragraph) is written whole, as
/// a part that cannot splice is.
fn rewriting_loses_source_runs(xml: &str) -> bool {
    source_rewrite_loss(xml, false, true).is_some()
}

/// Whether a paragraph holds more than text, tabs, line breaks and fields that stand on their own,
/// of which the model may write less: one whose formatting alone changed keeps its source bytes
/// then, and not the format.
fn holds_more_than_words(xml: &str) -> bool {
    let mut settings = None;
    let mut more = false;
    for tag in xml.split('<').skip(1) {
        let mut name = tag.split(|c: char| c.is_whitespace() || matches!(c, '/' | '>'));
        let closes = tag.starts_with('/');
        let Some(name) = name.nth(usize::from(closes)) else {
            continue;
        };
        if let Some(open) = settings {
            settings = Some(open).filter(|open| !closes || *open != name);
        } else if matches!(name, "w:pPr" | "w:rPr") {
            let empty = tag.split('>').next().is_some_and(|tag| tag.ends_with('/'));
            settings = (!empty).then_some(name);
        } else {
            more |= !matches!(
                name,
                "w:p"
                    | "w:r"
                    | "w:t"
                    | "w:tab"
                    | "w:br"
                    | "w:fldChar"
                    | "w:instrText"
                    | "w:proofErr"
                    | "w:lastRenderedPageBreak"
            );
        }
    }
    more || rewriting_loses_source_runs(xml)
}

/// [`rewriting_loses_source_runs`] for a paragraph whose changes were decided: a field nested in
/// another or inside a hyperlink does not count. A part written whole writes that paragraph from
/// the model too, and every other one with it. Not for a part where a line before the last holds a
/// page or column break: the model can keep it with the next line, and both would hold it.
fn deciding_loses_source_runs(xml: &str) -> bool {
    source_rewrite_loss(xml, false, false).is_some()
}

/// The source paragraphs of a package, each part read once.
pub(crate) struct SourceParagraphs {
    index: Arc<SourceIndex>,
    parts: HashMap<usize, Option<(String, Vec<std::ops::Range<usize>>)>>,
}

impl SourceParagraphs {
    pub(crate) fn new(index: Arc<SourceIndex>) -> Self {
        Self {
            index,
            parts: HashMap::new(),
        }
    }

    /// Why saving the paragraph seeded as `key` rewritten from the model would lose content of
    /// its source (see [`rewriting_loses_source_runs`]; a content control inside it counts too).
    /// `None` for a paragraph with no source, or one that rewrites whole.
    pub(crate) fn rewrite_loss(&mut self, key: &str) -> Option<KeptReason> {
        let ((part, ordinal), _) = self.index.view_of(key)?;
        let index = &self.index;
        let source = &index.parts[part];
        let Some((xml, cell_controls)) = self.parts.entry(part).or_insert_with(|| {
            let xml = index.part_xml(source)?;
            let controls = cell_control_spans(&xml)?;
            Some((xml, controls))
        }) else {
            return Some(KeptReason::Unreadable);
        };
        let Some(start) = source
            .occurrence(ordinal)
            .map(|occurrence| occurrence.tag.start)
        else {
            return Some(KeptReason::Unreadable);
        };
        if cell_controls.iter().any(|span| span.contains(&start)) {
            return Some(KeptReason::ContentControl);
        }
        let paragraph = xml
            .get(start..)
            .and_then(|rest| Some(&rest[docx_parse::serializer::element_span(rest, &[])?]));
        match paragraph {
            Some(paragraph) => source_rewrite_loss(paragraph, true, true),
            None => Some(KeptReason::Unreadable),
        }
    }
}

/// The spans of `xml` taken by content controls that wrap a table cell (a `w:sdt` whose parent is
/// a `w:tr`): rewriting a row drops such a wrapper, so the paragraphs inside one are kept.
/// `None` on markup it cannot follow.
fn cell_control_spans(xml: &str) -> Option<Vec<std::ops::Range<usize>>> {
    let mut spans = Vec::new();
    let mut open: Vec<(&str, usize)> = Vec::new();
    let mut at = 0;
    while let Some(found) = xml[at..].find('<') {
        let start = at + found;
        let rest = &xml[start..];
        if let Some((_, close)) = [
            ("<!--", "-->"),
            ("<![CDATA[", "]]>"),
            ("<?", "?>"),
            ("<!", ">"),
        ]
        .into_iter()
        .find(|(open, _)| rest.starts_with(open))
        {
            at = start + rest.find(close)? + close.len();
            continue;
        }
        let end = start + find_tag_end(rest)?;
        let tag = &xml[start + 1..end];
        at = end + 1;
        let name = tag
            .trim_start_matches('/')
            .split(|c: char| c.is_whitespace() || c == '/')
            .next()
            .unwrap_or_default();
        if tag.starts_with('/') {
            let (opened, from) = open.pop()?;
            if opened != name {
                return None;
            }
            if name == "w:sdt" && open.last().is_some_and(|(parent, _)| *parent == "w:tr") {
                spans.push(from..at);
            }
        } else if !tag.ends_with('/') {
            open.push((name, start));
        }
    }
    open.is_empty().then_some(spans)
}

fn source_rewrite_loss(
    xml: &str,
    content_controls: bool,
    nested_fields: bool,
) -> Option<KeptReason> {
    let mut hyperlinks = 0usize;
    let mut fields = 0usize;
    let mut rest = xml;
    'scan: while let Some(at) = rest.find('<') {
        rest = &rest[at..];
        for (open, close) in [("<!--", "-->"), ("<![CDATA[", "]]>"), ("<?", "?>")] {
            if rest.starts_with(open) {
                let Some(end) = rest.find(close) else {
                    return Some(KeptReason::Unreadable);
                };
                rest = &rest[end + close.len()..];
                continue 'scan;
            }
        }
        let Some(end) = find_tag_end(rest) else {
            return Some(KeptReason::Unreadable);
        };
        let tag = &rest[1..end];
        rest = &rest[end + 1..];
        let closing = tag.starts_with('/');
        let empty = tag.ends_with('/');
        let name = tag
            .trim_start_matches('/')
            .split(|c: char| c.is_whitespace() || c == '/')
            .next()
            .unwrap_or_default();
        let local = name.rsplit_once(':').map_or(name, |(_, local)| local);
        match local {
            "AlternateContent" => return Some(KeptReason::AlternateContent),
            "br" if tag.contains("\"page\"") || tag.contains("\"column\"") => {
                return Some(KeptReason::Break);
            }
            "sdt" if content_controls => return Some(KeptReason::ContentControl),
            "hyperlink" if !empty => {
                if closing {
                    hyperlinks = hyperlinks.saturating_sub(1);
                } else {
                    hyperlinks += 1;
                }
            }
            "bookmarkStart" | "bookmarkEnd" | "permStart" | "permEnd" if hyperlinks > 0 => {
                return Some(KeptReason::HyperlinkMarker);
            }
            "fldChar" if nested_fields && !closing => {
                if hyperlinks > 0 {
                    return Some(KeptReason::Field);
                }
                if tag.contains("\"begin\"") {
                    fields += 1;
                    if fields > 1 {
                        return Some(KeptReason::Field);
                    }
                } else if tag.contains("\"end\"") {
                    fields = fields.saturating_sub(1);
                }
            }
            _ => {}
        }
    }
    None
}

/// `units` without, and then with, the segments after the last pilcrow.
/// Whether a story of `part` ends with inline content after its last pilcrow. Such a part
/// splices only since the unchanged tail is accepted; before, it was always written whole.
fn ends_with_inline_tail(seeded: &HashMap<String, Arc<StoryState>>, part: &SourcePart) -> bool {
    part_stories(seeded, part)
        .values()
        .any(|state| split_tail(&state.units).1.is_some_and(|tail| tail.inline))
}

/// Whether a paragraph's change is of run formatting alone: its markers, content, paragraph
/// properties and every other run attribute are as they were.
fn formatting_alone(was: &UnitState, now: &UnitState) -> bool {
    let (Some(seeded), Some(live)) = (was.segments.as_deref(), now.segments.as_deref()) else {
        return false;
    };
    was.markers == now.markers
        && segments_without_formatting(seeded) == segments_without_formatting(live)
}

/// A paragraph's segments without their run attributes, adjacent text joined, as text that
/// changes formatting only splits or merges where the attributes differ.
fn segments_without_formatting(
    segments: &[crate::StorySegment],
) -> Vec<(crate::SegmentContent, BTreeMap<String, yrs::Any>)> {
    let mut contents: Vec<(crate::SegmentContent, BTreeMap<String, yrs::Any>)> = Vec::new();
    for segment in segments {
        let attributes: BTreeMap<String, yrs::Any> = segment
            .attributes
            .iter()
            .filter(|(key, value)| {
                !crate::format::FORMATTING_ATTRS.contains(&key.as_str())
                    && **value != yrs::Any::Null
            })
            .map(|(key, value)| (key.clone(), value.clone()))
            .collect();
        if let crate::SegmentContent::Text(text) = &segment.content
            && let Some((crate::SegmentContent::Text(joined), last)) = contents.last_mut()
            && *last == attributes
        {
            joined.push_str(text);
        } else {
            contents.push((segment.content.clone(), attributes));
        }
    }
    contents
}

fn split_tail(units: &[UnitState]) -> (&[UnitState], Option<&UnitState>) {
    match units.split_last() {
        Some((tail, rest)) if tail.key.is_none() => (rest, Some(tail)),
        _ => (units, None),
    }
}

fn holder_ref(scan: &Scan, source: Option<&SourceIndex>, holder: Holder) -> Option<ParagraphRef> {
    match holder {
        Holder::Pilcrow(index) => Some(scan.pilcrows[index].session_ref()),
        Holder::Occurrence(part, ordinal) => {
            let source = source?;
            Some(ParagraphRef::Source(
                source.reference(&source.parts[part], ordinal),
            ))
        }
        Holder::Retired => None,
    }
}

#[cfg(test)]
mod tests {
    use super::*;
    use crate::{
        EditHistory, EditOperation, EditRequest, EditSource, EditStep, FormatPolicy,
        ParagraphInput, ParagraphTarget, Position, StoryRange, TargetEdge, UndoSession,
    };

    const DATE: &str = "2026-09-24T00:00:00Z";

    fn ctx() -> EditCtx {
        EditCtx::local("", DATE)
    }

    #[test]
    fn r2_checkpoint_seen_ids_cap() {
        use crate::MAX_UPDATE_BYTES;

        let doc = EditingDoc::new(1);
        let base = crate::checkpoint::base_bytes(&doc);
        doc.with_seen(&doc.yrs_doc().transact(), |seen| {
            seen.keys.insert("x".repeat(MAX_UPDATE_BYTES));
        });
        assert!(matches!(
            doc.checkpoint(&base),
            Err(crate::EditError::InvalidUpdate(message))
                if message == format!("checkpoint identities exceed {MAX_UPDATE_BYTES} bytes")
        ));
    }

    fn save_seed_package(body: &str) -> Vec<u8> {
        ooxml_opc::rezip_parts(&[
            (
                "[Content_Types].xml".to_owned(),
                br#"<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/><Override PartName="/word/document.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"/></Types>"#.to_vec(),
            ),
            (
                "_rels/.rels".to_owned(),
                br#"<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="doc" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="word/document.xml"/></Relationships>"#.to_vec(),
            ),
            (
                "word/document.xml".to_owned(),
                format!(r#"<w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main" xmlns:w14="http://schemas.microsoft.com/office/word/2010/wordml"><w:body>{body}</w:body></w:document>"#).into_bytes(),
            ),
        ])
        .unwrap()
    }

    fn body_tables(doc: &EditingDoc) -> Vec<(u32, u32)> {
        let index = doc.source_index().unwrap();
        let body = index.part("/word/document.xml").unwrap();
        body.body_tables.iter().map(|r| (r.start, r.end)).collect()
    }

    const TABLE_BODY: &str = "<w:tbl><w:tr><w:tc><w:p/></w:tc></w:tr></w:tbl><w:p/><w:p/>";

    #[test]
    fn body_tables_require_local_default_limits_and_plain_xml() {
        let bytes = save_seed_package(TABLE_BODY);
        let doc = EditingDoc::new(1);
        crate::seed_from_docx(&doc, &bytes).unwrap();
        assert_eq!(body_tables(&doc), [(0, 1)]);

        let defaults = docx_parse::ParseLimits::default();
        let p = defaults.max_paragraphs;
        let b = defaults.max_xml_bytes;
        for (max_paragraphs, max_xml_bytes) in [(p - 1, b), (p, b), (p + 1, b), (p, b - 1)] {
            let limits = docx_parse::ParseLimits {
                max_paragraphs,
                max_xml_bytes,
                ..Default::default()
            };
            let doc = EditingDoc::new(7);
            crate::seed_from_docx_with_generation_and_limits(&doc, &bytes, "local", &limits, true)
                .unwrap();
            assert_eq!(body_tables(&doc).len(), usize::from(limits == defaults));
        }

        let scratch = EditingDoc::new(1);
        crate::seed_from_docx_with_generation_and_limits(
            &scratch,
            &bytes,
            "save",
            &docx_parse::ParseLimits::default(),
            false,
        )
        .unwrap();
        assert!(body_tables(&scratch).is_empty());

        let commented = save_seed_package(&format!("<!--before-->{TABLE_BODY}"));
        assert!(body_tables(bytes_session(&commented).engine.doc()).is_empty());
        let supplied = EditingDoc::new(1);
        let digest = crate::seed::package_digest(&bytes);
        let (envelope, parts, _, depth) =
            crate::seed::parse_docx_package_with_media(bytes.as_slice().into(), digest).unwrap();
        crate::seed_from_parsed_docx(&supplied, envelope, parts, &bytes, depth).unwrap();
        assert!(body_tables(&supplied).is_empty());
    }

    #[test]
    fn body_tables_stay_local_across_replica_open_and_peer_bootstrap() {
        use crate::session::{EditSessionCore, Host};

        let bytes = save_seed_package(TABLE_BODY);
        let session = bytes_session(&bytes);
        let host = session.engine.doc();
        assert_eq!(body_tables(host), [(0, 1)]);
        let state = host.encode_state_as_update_v1();
        let metadata = host.encode_peer_metadata().unwrap();
        let mut parts = ooxml_opc::unzip_parts(&bytes).unwrap();
        parts.push(("other.xml".to_owned(), b"<other/>".to_vec()));
        let other = ooxml_opc::rezip_parts(&parts).unwrap();
        for local in [Some(&bytes), Some(&other), None] {
            let peer = EditSessionCore::new(42, Host::deterministic());
            if let Some(local) = local {
                let digest = crate::seed::package_digest(&bytes);
                peer.open_docx(local, false, None, Some(digest)).unwrap();
                assert_eq!(body_tables(peer.engine.doc()), [(0, 1)]);
            }
            peer.bootstrap_peer(&state, &metadata, Some(bytes.clone()))
                .unwrap();
            if local == Some(&bytes) {
                assert_eq!(body_tables(peer.engine.doc()), [(0, 1)]);
            } else {
                assert!(body_tables(peer.engine.doc()).is_empty());
            }
        }

        let seed = EditingDoc::new(crate::SEED_CLIENT_START);
        let joined = EditingDoc::new(43);
        joined.join_seeded(&seed, bytes.into(), 17).unwrap();
        assert!(body_tables(&joined).is_empty());
    }

    #[test]
    fn a_local_table_range_requires_the_same_part_and_occurrences() {
        let session = bytes_session(&save_seed_package(TABLE_BODY));
        let doc = session.engine.doc();
        let own = doc.source_index().unwrap();
        let wire = serde_json::to_value(own.as_ref()).unwrap();
        assert!(wire["parts"][0].get("body_tables").is_none());
        let mut matching: SourceIndex = serde_json::from_value(wire.clone()).unwrap();
        matching.attach_peer_source(own.bytes()).unwrap();
        matching.keep_body_tables(doc);
        assert_eq!(matching.parts[0].body_tables.len(), 1);
        assert_eq!(matching.parts[0].body_tables[0], 0..1);
        for mismatch in ["uri", "occurrence", "digest"] {
            let mut index: SourceIndex = serde_json::from_value(wire.clone()).unwrap();
            let part = &mut index.parts[0];
            assert!(part.body_tables.is_empty());
            match mismatch {
                "uri" => part.uri = "/word/other.xml".into(),
                "occurrence" => part.occurrences[0].tag.start += 1,
                _ => part.sha256 = "0".repeat(64),
            }
            index.attach_peer_source(own.bytes()).unwrap();
            index.keep_body_tables(doc);
            assert!(index.parts[0].body_tables.is_empty());
        }
    }

    #[test]
    fn deletion_before_or_after_a_fork_requires_a_local_table_range() {
        use crate::save::session::{SessionSaveError, Unsupported};
        use crate::session::{EditSessionCore, Host};

        let notes = r#"<w:p w14:paraId="10000006"><w:r><w:t>Notes.</w:t></w:r></w:p>"#;
        let body = TABLE_BODY.replace("</w:tbl><w:p/>", &format!("</w:tbl>{notes}"));
        let bytes = save_seed_package(&body);
        let xml = |bytes: &[u8]| {
            let (_, part) = ooxml_opc::unzip_parts(bytes)
                .unwrap()
                .into_iter()
                .find(|(path, _)| path == "word/document.xml")
                .unwrap();
            String::from_utf8(part).unwrap()
        };
        let delete = |doc: &EditingDoc| {
            let request = EditRequest {
                expect_version: doc.version(),
                source: EditSource::Agent,
                history: EditHistory::None,
                steps: vec![EditStep::new(EditOperation::DeleteParagraphs {
                    story: "body".into(),
                    first_para_id: "10000006".into(),
                    last_para_id: "10000006".into(),
                })],
            };
            doc.apply_edits(&request, &UndoSession::new())
                .unwrap()
                .unwrap();
        };
        for edit_first in [false, true] {
            let session = bytes_session(&bytes);
            if edit_first {
                delete(session.engine.doc());
            }
            let state = session.encode_state();
            let metadata = session.encode_peer_metadata().unwrap();
            let sidecar = session.encode_edit_provenance_for_transfer(&state, None);
            for local in [true, false] {
                let copy = EditSessionCore::new(42, Host::deterministic());
                if local {
                    copy.open_docx(&bytes, false, None, None).unwrap();
                }
                let source = Some(bytes.clone());
                copy.bootstrap_peer_with_provenance(&state, &metadata, source, &sidecar)
                    .unwrap();
                let doc = copy.engine.doc();
                if !edit_first {
                    delete(doc);
                }
                if local {
                    PART_XML_READS.with(|count| count.set(0));
                    let plan = copy
                        .paragraph_save_plan_with_local_provenance(true)
                        .unwrap();
                    PART_XML_READS.with(|count| assert_eq!(count.get(), 0));
                    let plan: serde_json::Value = serde_json::from_str(&plan).unwrap();
                    assert_eq!(plan["splicedParts"][0]["removed"], serde_json::json!([1]));
                    let saved = doc.save_docx().unwrap();
                    assert_eq!(xml(&saved.bytes), xml(&bytes).replace(notes, ""));
                } else {
                    assert!(matches!(
                        doc.save_docx(),
                        Err(SessionSaveError::Unsupported(Unsupported::WholePart { part }))
                            if part == "word/document.xml"
                    ));
                }
            }
        }
    }

    fn save_seed_session() -> crate::session::EditSessionCore {
        let bytes =
            save_seed_package(r#"<w:p w14:paraId="00000001"><w:r><w:t>Seed</w:t></w:r></w:p>"#);
        let session =
            crate::session::EditSessionCore::new(41, crate::session::Host::deterministic());
        session.open_docx(&bytes, true, None, None).unwrap();
        session
    }

    fn save_plan_doc() -> EditingDoc {
        let bytes = ooxml_opc::rezip_parts(&crate::seed::fixture::principal_parts()).unwrap();
        let doc = EditingDoc::new(41);
        crate::seed_from_docx(&doc, &bytes).unwrap();
        doc
    }

    fn save_plans_agree(doc: &EditingDoc) {
        let plan = doc.paragraph_save_plan();
        assert_eq!(plan, doc.paragraph_save_plan());
        let states = story_states(doc);
        doc.save_story_states.lock().unwrap().clear();
        doc.save_story_cache_disabled.store(true, Ordering::Relaxed);
        let fresh_plan = doc.paragraph_save_plan();
        doc.save_story_cache_disabled
            .store(false, Ordering::Relaxed);
        assert_eq!(plan, fresh_plan);
        assert_eq!(plan, doc.paragraph_save_plan());
        let txn = doc.yrs_doc().transact();
        let mut fresh = story_states_within(doc, &txn, None).unwrap();
        let source = doc.source_index().unwrap();
        let seeded = units_by_key(source.seed_states());
        for (story, state) in &mut fresh {
            let state = Arc::get_mut(state).unwrap();
            for (unit, cached) in state.units.iter_mut().zip(&states[story].units) {
                if cached.segments.is_none() {
                    let (_, seed) = seeded[unit.key.as_deref().unwrap()];
                    assert_eq!(unit.digest, seed.digest);
                    assert_eq!(unit.content_digest, seed.content_digest);
                    assert!(seed.segments.is_some());
                    unit.segments = None;
                }
            }
        }
        assert_eq!(states, fresh);
    }

    fn save_plan_media(bytes: Vec<u8>) -> docx_parse::media::MediaTable {
        let package =
            ooxml_opc::rezip_parts(&[("word/media/picture.png".to_owned(), bytes)]).unwrap();
        docx_parse::media::MediaTable::new(
            ooxml_opc::RetainedPackage::new(Arc::from(package)).unwrap(),
        )
        .unwrap()
    }

    #[test]
    fn cell_control_spans_include_tags_with_quoted_greater_than() {
        for (double, single) in [("ab", "cd"), ("a>b", "c>d")] {
            let control = format!(
                r#"<w:sdt><w:sdtPr><w:alias w:val="{double}" w:other='{single}'/></w:sdtPr><w:sdtContent><w:tc><w:p><w:r><w:t>Cell</w:t></w:r></w:p></w:tc></w:sdtContent></w:sdt>"#
            );
            let xml = format!("<w:tr>{control}</w:tr>");
            let start = "<w:tr>".len();
            let spans = cell_control_spans(&xml).unwrap();
            assert_eq!(spans.len(), 1);
            assert_eq!(spans[0], start..start + control.len());
        }
    }

    #[test]
    fn source_rewrite_loss_reads_attributes_after_quoted_greater_than() {
        for (double, single) in [("ab", "cd"), ("a>b", "c>d")] {
            for (kind, expected) in [("page", Some(KeptReason::Break)), ("textWrapping", None)] {
                let xml = format!(
                    r#"<w:p><w:r><w:br w:label="{double}" w:other='{single}' w:type="{kind}"/></w:r></w:p>"#
                );
                assert_eq!(source_rewrite_loss(&xml, false, true), expected);
            }
        }
    }

    #[test]
    fn deciding_a_nested_field_does_not_hide_what_stands_behind_it() {
        let begin = r#"<w:r><w:fldChar w:fldCharType="begin"/></w:r>"#;
        let end = r#"<w:r><w:fldChar w:fldCharType="end"/></w:r>"#;
        let page = r#"<w:r><w:br w:type="page"/></w:r>"#;
        for fields in [
            format!("{begin}{begin}{end}{end}"),
            format!(r#"<w:hyperlink w:anchor="a">{begin}{end}</w:hyperlink>"#),
        ] {
            let alone = format!("<w:p>{fields}</w:p>");
            assert_eq!(
                source_rewrite_loss(&alone, true, true),
                Some(KeptReason::Field)
            );
            assert!(rewriting_loses_source_runs(&alone));
            assert!(!deciding_loses_source_runs(&alone));
            let with_break = format!("<w:p>{fields}{page}</w:p>");
            assert!(deciding_loses_source_runs(&with_break));
        }
    }

    #[test]
    fn a_line_of_words_holds_text_breaks_tabs_and_fields() {
        let line = |held: &str| {
            format!(
                r#"<w:p w:rsidR="00AB12CD"><w:pPr><w:jc w:val="center"/><w:rPr><w:b/></w:rPr></w:pPr><w:r><w:rPr><w:rFonts w:ascii="Arial"/></w:rPr><w:t xml:space="preserve">a b</w:t>{held}</w:r></w:p>"#
            )
        };
        let page = r#"<w:fldChar w:fldCharType="begin"/><w:instrText> PAGE </w:instrText>"#;
        for held in ["", "<w:tab/>", "<w:br/>", "<w:t/>", page] {
            assert!(!holds_more_than_words(&line(held)), "{held}");
        }
        for held in [
            r#"<w:ptab w:alignment="right"/>"#,
            "<w:object/>",
            r#"<w:sym w:char="F04A"/>"#,
            r#"<w:br w:type="page"/>"#,
            "</w:r><w:smartTag/><w:r>",
        ] {
            assert!(holds_more_than_words(&line(held)), "{held}");
        }
    }

    #[test]
    fn reformatting_loses_fields_reads_past_quoted_greater_than() {
        for (double, single) in [("ab", "cd"), ("a>b", "c>d")] {
            let link = format!(r#"<w:hyperlink w:tooltip="{double}" w:other='{single}'/>"#);
            let field = format!(
                r#"<w:r><w:fldChar w:label="{double}" w:other='{single}' w:fldCharType="begin"/></w:r>"#
            );
            let xml = format!("<w:p>{link}{field}</w:p>");
            assert!(!reformatting_loses_fields(&xml));

            let first = r#"<w:r><w:fldChar w:fldCharType="begin"/></w:r>"#;
            let xml = format!("<w:p>{first}{field}</w:p>");
            assert!(reformatting_loses_fields(&xml));
        }
    }

    #[test]
    fn combined_draws_span_the_full_64_bit_range() {
        assert!(combine_draws(0.999_999_999, 0.999_999_999) >= 1u64 << 53);
        assert_eq!(combine_draws(0.0, 0.0), 0);
        assert_eq!(combine_draws(0.5, 0.0), 1u64 << 63);
        assert_eq!(combine_draws(0.0, 0.5), 1u64 << 31);
        assert_eq!(
            combine_draws(1.0 - f64::EPSILON, 1.0 - f64::EPSILON),
            u64::MAX
        );
    }

    #[test]
    fn cached_save_plans_match_fresh_states_across_edits_undo_and_remote_updates() {
        let doc = save_plan_doc();
        save_plans_agree(&doc);
        doc.insert_text(
            &ctx(),
            Position::new("body", 0),
            "New ",
            FormatPolicy::Plain,
        )
        .unwrap();
        save_plans_agree(&doc);
        {
            let cache = doc.save_story_states.lock().unwrap();
            let body = &cache.entries["body"].state;
            assert!(body.units[0].segments.is_some());
            assert!(
                body.units
                    .iter()
                    .skip(1)
                    .any(|unit| unit.segments.is_none())
            );
        }
        doc.delete_range(&ctx(), StoryRange::new("body", 0, 4))
            .unwrap();
        save_plans_agree(&doc);
        {
            let source = doc.source_index().unwrap();
            let cache = doc.save_story_states.lock().unwrap();
            assert!(Arc::ptr_eq(
                &cache.entries["body"].state,
                &source.seed_states()["body"]
            ));
        }
        doc.insert_text(
            &ctx(),
            Position::new("body", 0),
            "Again ",
            FormatPolicy::Plain,
        )
        .unwrap();
        save_plans_agree(&doc);
        doc.delete_range(&ctx(), StoryRange::new("body", 0, 6))
            .unwrap();
        save_plans_agree(&doc);

        let cell = {
            let txn = doc.yrs_doc().transact();
            let scan = doc.committed_scan(&txn);
            scan.stories
                .iter()
                .find(|story| crate::structured::source::cell_table(story).is_some())
                .unwrap()
                .clone()
        };
        for story in ["hf:rIdHeader1", "hf:rIdFooter1", "fn:1", cell.as_str()] {
            doc.insert_text(
                &ctx(),
                Position::new(story, 0),
                "Edited ",
                FormatPolicy::Plain,
            )
            .unwrap();
            save_plans_agree(&doc);
        }
        let para_id = doc.paragraphs("body").unwrap()[0].para_id.clone();
        doc.set_paragraph_attr(&para_id, "alignment", Any::from("center"))
            .unwrap();
        save_plans_agree(&doc);
        doc.apply_raw_ops(
            "body",
            vec![crate::RawOp::Format {
                index: 0,
                len: 1,
                attrs: yrs::types::Attrs::from([("bold".into(), Any::Bool(true))]),
            }],
            &ctx(),
        )
        .unwrap();
        save_plans_agree(&doc);

        let comment = doc
            .add_comment(
                &[StoryRange::new("body", 0, 2)],
                "Ada",
                DATE,
                Any::from("hi"),
            )
            .unwrap();
        save_plans_agree(&doc);
        doc.set_comment_ranges(&comment, &[StoryRange::new("hf:rIdHeader1", 1, 3)])
            .unwrap();
        save_plans_agree(&doc);
        doc.apply_raw_ops(
            "body",
            vec![crate::RawOp::RemoveComment { id: comment }],
            &ctx(),
        )
        .unwrap();
        save_plans_agree(&doc);

        doc.insert_embed(
            &ctx(),
            Position::new("body", 0),
            "image",
            vec![("src".to_owned(), Any::from("media:0"))],
        )
        .unwrap();
        save_plans_agree(&doc);
        let before = story_states(&doc)["body"].fingerprint;
        doc.install_media(save_plan_media(vec![1, 2, 3, 4]));
        save_plans_agree(&doc);
        assert_ne!(before, story_states(&doc)["body"].fingerprint);

        let mut undo = doc.undo_manager();
        doc.insert_text(
            &ctx(),
            Position::new("body", 1),
            "undo",
            FormatPolicy::Plain,
        )
        .unwrap();
        save_plans_agree(&doc);
        assert!(undo.undo());
        save_plans_agree(&doc);
        assert!(undo.redo());
        save_plans_agree(&doc);

        let remote = EditingDoc::new(9);
        remote
            .apply_update_v1(&doc.encode_state_as_update_v1())
            .unwrap();
        remote
            .insert_text(
                &ctx(),
                Position::new("hf:rIdHeader1", 0),
                "Remote ",
                FormatPolicy::Plain,
            )
            .unwrap();
        doc.apply_update_v1(
            &remote
                .encode_diff_v1(&doc.encode_state_vector_v1())
                .unwrap(),
        )
        .unwrap();
        save_plans_agree(&doc);
    }

    #[test]
    fn unchanged_save_plans_skip_fingerprints_and_body_edits_only_hash_body() {
        let doc = save_plan_doc();
        let plan = doc.paragraph_save_plan();
        STORY_FINGERPRINTS.with(|count| count.set(0));
        assert_eq!(plan, doc.paragraph_save_plan());
        STORY_FINGERPRINTS.with(|count| assert_eq!(count.get(), 0));
        doc.insert_text(&ctx(), Position::new("body", 0), "x", FormatPolicy::Plain)
            .unwrap();
        doc.paragraph_save_plan();
        STORY_FINGERPRINTS.with(|count| assert_eq!(count.get(), 1));
        save_plans_agree(&doc);
    }

    #[test]
    fn save_plans_read_the_source_part_once_for_multiple_ambiguous_replacements() {
        let body: String = (1..=3)
            .map(|id| {
                format!(
                    r#"<w:p w14:paraId="{id:08X}"><w:r><w:t>k</w:t></w:r><w:r><w:t>AB</w:t></w:r><w:r><w:t>z</w:t></w:r></w:p>"#
                )
            })
            .collect();
        let doc = EditingDoc::new(41);
        crate::seed_from_docx(&doc, &save_seed_package(&body)).unwrap();
        for start in [0, 5, 10] {
            doc.replace_range(&ctx(), StoryRange::new("body", start, start + 4), "kBAz")
                .unwrap();
        }

        for use_local_provenance in [true, false] {
            let mut provenance_net = 0;
            PART_XML_READS.with(|count| count.set(0));
            let plan = doc.paragraph_save_plan_with_local_provenance(
                use_local_provenance,
                &mut provenance_net,
                None,
                false,
                true,
            );
            PART_XML_READS.with(|count| assert_eq!(count.get(), 1));
            assert_eq!(provenance_net, if use_local_provenance { 3 } else { 0 });
            let part = &plan.spliced_parts[0];
            assert_eq!(part.part, "word/document.xml");
            assert_eq!(part.paragraph_patches.len(), 3);
            assert!(part.legacy_paragraphs.is_empty());
        }
    }

    #[test]
    fn a_save_walks_the_shared_document_once_for_all_edited_stories() {
        let line = |id: u32, text: &str| {
            format!(r#"<w:p w14:paraId="{id:08X}"><w:r><w:t>{text}</w:t></w:r></w:p>"#)
        };
        let row = |id: u32| format!("<w:tr><w:tc><w:tcPr/>{}</w:tc></w:tr>", line(id, "abc"));
        let rows: String = (1..=3).map(row).collect();
        let passage = r#"<w:p w14:paraId="00000009"><w:permStart w:id="1" w:edGrp="everyone"/><w:r><w:t>open</w:t></w:r><w:permEnd w:id="1"/></w:p>"#;
        let body = format!(
            "<w:tbl><w:tblPr/><w:tblGrid><w:gridCol w:w=\"2000\"/></w:tblGrid>{rows}</w:tbl>{passage}"
        );
        let doc = EditingDoc::new(41);
        crate::seed_from_docx(&doc, &save_seed_package(&body)).unwrap();
        let walks = || crate::provenance::STORY_START_WALKS.with(|walks| walks.replace(0));
        walks();
        doc.paragraph_save_plan();
        assert_eq!(walks(), 0);
        for row in 0..3 {
            let story = format!("body:t0:r{row}c0");
            doc.insert_text(&ctx(), Position::new(story, 1), "x", FormatPolicy::Plain)
                .unwrap();
        }
        let plan = doc.paragraph_save_plan();
        assert_eq!(plan.spliced_parts[0].stayed.len(), 3);
        assert_eq!(walks(), 1);
    }

    #[test]
    fn a_save_asks_for_the_lines_of_each_edited_control_and_no_others() {
        let asked = |controls: u32| {
            let line = |id: u32, text: &str| {
                format!(r#"<w:p w14:paraId="{id:08X}"><w:r>{text}</w:r></w:p>"#)
            };
            let control = |at: u32| {
                let first = line(2 * at + 1, r#"<w:t>abc</w:t><w:br w:type="page"/>"#);
                let second = line(2 * at + 2, "<w:t>def</w:t>");
                format!("<w:sdt><w:sdtPr/><w:sdtContent>{first}{second}</w:sdtContent></w:sdt>")
            };
            let body: String = (0..controls).map(control).collect();
            let doc = EditingDoc::new(41);
            crate::seed_from_docx(&doc, &save_seed_package(&body)).unwrap();
            for at in 0..controls {
                let story = format!("body:sdt{at}");
                doc.insert_text(&ctx(), Position::new(story, 1), "x", FormatPolicy::Plain)
                    .unwrap();
            }
            BREAK_LINES.with(|lines| lines.set(0));
            let plan = doc.paragraph_save_plan();
            assert_eq!(
                plan.break_places.map(|places| places.len()),
                Some(controls as usize)
            );
            BREAK_LINES.with(Cell::get)
        };
        assert!(asked(20) > 0);
        assert_eq!(asked(40), 2 * asked(20));
    }

    #[test]
    fn save_plans_share_story_states_with_the_cache() {
        let doc = save_plan_doc();
        doc.insert_text(&ctx(), Position::new("body", 0), "x", FormatPolicy::Plain)
            .unwrap();
        doc.paragraph_save_plan();
        let before = story_states(&doc);
        {
            let cache = doc.save_story_states.lock().unwrap();
            for (story, state) in &before {
                assert!(Arc::ptr_eq(state, &cache.entries[story].state));
            }
        }
        doc.paragraph_save_plan();
        let after = story_states(&doc);
        for (story, state) in &before {
            assert!(Arc::ptr_eq(state, &after[story]));
        }
    }

    #[test]
    fn edited_save_states_only_retain_changed_unit_segments_and_projections() {
        let doc = save_plan_doc();
        let source = doc.source_index().unwrap();
        let seeded = source.seed_states();
        let seeded_units = units_by_key(seeded);
        assert!(seeded["body"].units.len() > 1);
        assert!(
            seeded["body"]
                .units
                .iter()
                .any(|unit| !unit.block_content.is_empty())
        );
        let edited = doc.paragraphs("body").unwrap()[0].para_id.clone();
        doc.insert_text(&ctx(), Position::new("body", 0), "x", FormatPolicy::Plain)
            .unwrap();
        let mut previous = None;
        for _ in 0..2 {
            UNIT_PROJECTIONS.with(|count| count.set(0));
            let plan = doc.paragraph_save_plan();
            UNIT_PROJECTIONS.with(|count| {
                assert_eq!(count.get(), usize::from(previous.is_none()));
            });
            if let Some(previous) = &previous {
                assert_eq!(previous, &plan);
            }
            previous = Some(plan);
            let cache = doc.save_story_states.lock().unwrap();
            let body = &cache.entries["body"];
            assert!(!body.pending_trim);
            let retained: Vec<_> = body
                .state
                .units
                .iter()
                .filter(|unit| {
                    unit.segments
                        .as_ref()
                        .is_some_and(|segments| !segments.is_empty())
                })
                .map(|unit| unit.key.as_deref().unwrap())
                .collect();
            assert_eq!(retained, [edited.as_str()]);
            for unit in &body.state.units {
                let key = unit.key.as_deref().unwrap();
                let (_, seed) = seeded_units[key];
                if key == edited {
                    assert!(!Arc::ptr_eq(&unit.projection, &seed.projection));
                } else {
                    assert!(unit.segments.is_none());
                    assert!(Arc::ptr_eq(&unit.projection, &seed.projection));
                }
            }
        }
        save_plans_agree(&doc);
    }

    #[test]
    fn uncached_save_plans_bypass_story_states() {
        let doc = save_plan_doc();
        doc.insert_text(&ctx(), Position::new("body", 0), "x", FormatPolicy::Plain)
            .unwrap();
        let plan = doc.paragraph_save_plan();
        let stories = doc.save_story_states.lock().unwrap().entries.len();
        doc.save_story_states.lock().unwrap().clear();
        doc.save_story_cache_disabled.store(true, Ordering::Relaxed);
        STORY_FINGERPRINTS.with(|count| count.set(0));
        for _ in 0..2 {
            assert_eq!(plan, doc.paragraph_save_plan());
            assert!(doc.save_story_states.lock().unwrap().entries.is_empty());
        }
        STORY_FINGERPRINTS.with(|count| assert_eq!(count.get(), 2 * stories));
        doc.save_story_cache_disabled
            .store(false, Ordering::Relaxed);
        save_plans_agree(&doc);
    }

    #[cfg(not(target_arch = "wasm32"))]
    #[test]
    #[ignore]
    fn save_plan_cache_bench() {
        fn prepared(bytes: &[u8], bypass: bool) -> EditingDoc {
            let doc = EditingDoc::new(41);
            crate::seed_from_docx(&doc, bytes).unwrap();
            let paragraphs: Vec<_> = doc
                .paragraphs("body")
                .unwrap()
                .into_iter()
                .filter(|paragraph| !paragraph.text.is_empty())
                .collect();
            let paragraph = &paragraphs[paragraphs.len() / 2];
            let position = doc.paragraph_mark_position(&paragraph.para_id).unwrap();
            doc.insert_text(&ctx(), position, "x", FormatPolicy::Plain)
                .unwrap();
            doc.save_story_cache_disabled
                .store(bypass, Ordering::Relaxed);
            doc
        }

        let Some(path) = std::env::var_os("BO_BENCH_DOCX") else {
            return;
        };
        let bytes = std::fs::read(path).unwrap();
        let mut samples: [Vec<f64>; 4] = std::array::from_fn(|_| Vec::with_capacity(15));
        for round in 0..15 {
            let modes = if round % 2 == 0 {
                [false, true]
            } else {
                [true, false]
            };
            for bypass in modes {
                let doc = prepared(&bytes, bypass);
                let started = std::time::Instant::now();
                let first = doc.paragraph_save_plan();
                let first_ms = started.elapsed().as_secs_f64() * 1000.0;
                let started = std::time::Instant::now();
                let repeat = doc.paragraph_save_plan();
                let repeat_ms = started.elapsed().as_secs_f64() * 1000.0;
                assert_eq!(first, repeat);
                samples[usize::from(bypass)].push(first_ms);
                samples[2 + usize::from(bypass)].push(repeat_ms);
            }
        }
        let medians = samples.map(|mut samples| {
            samples.sort_by(f64::total_cmp);
            samples[7]
        });
        println!(
            "PLANBENCH first_cache_ms={:.3} first_nocache_ms={:.3} repeat_cache_ms={:.3} repeat_nocache_ms={:.3}",
            medians[0], medians[1], medians[2], medians[3]
        );
    }

    #[cfg(not(target_arch = "wasm32"))]
    #[test]
    fn progress_hooks_can_reenter_before_save_seed_states_are_initialized() {
        use std::cell::RefCell;
        use std::rc::Rc;

        thread_local! {
            static TARGET: RefCell<Option<Rc<EditingDoc>>> = const { RefCell::new(None) };
            static RESULT: RefCell<Option<ParagraphSavePlan>> = const { RefCell::new(None) };
        }

        fn reenter() {
            ooxml_opc::progress::set_hook(None);
            let doc = TARGET.with(|target| Rc::clone(target.borrow().as_ref().unwrap()));
            let plan = doc.paragraph_save_plan();
            RESULT.with(|result| *result.borrow_mut() = Some(plan));
        }

        struct ResetHook;

        impl Drop for ResetHook {
            fn drop(&mut self) {
                ooxml_opc::progress::set_hook(None);
                TARGET.with(|target| *target.borrow_mut() = None);
                RESULT.with(|result| *result.borrow_mut() = None);
            }
        }

        let _reset = ResetHook;
        let body: String = (1..=ooxml_opc::progress::EVERY)
            .map(|id| {
                crate::engine::preview_fixture::paragraph(
                    id,
                    &crate::engine::preview_fixture::run("Seed"),
                )
            })
            .collect();
        let bytes = crate::engine::preview_fixture::document(&body);
        let doc = Rc::new(EditingDoc::new(41));
        crate::seed_from_docx(&doc, &bytes).unwrap();
        doc.insert_text(&ctx(), Position::new("body", 0), "x", FormatPolicy::Plain)
            .unwrap();
        let source = doc.source_index().unwrap();
        assert!(!source.seed_states_initialized());
        {
            let txn = doc.yrs_doc().transact();
            doc.committed_scan(&txn);
        }
        TARGET.with(|target| *target.borrow_mut() = Some(Rc::clone(&doc)));
        ooxml_opc::progress::set_hook(Some(reenter));
        let plan = doc.paragraph_save_plan();
        ooxml_opc::progress::set_hook(None);
        let nested = RESULT.with(|result| result.borrow_mut().take().unwrap());
        assert_eq!(plan, nested);
        save_plans_agree(&doc);
    }

    #[cfg(not(target_arch = "wasm32"))]
    #[test]
    fn progress_hooks_can_reenter_save_planning_without_publishing_cleared_states() {
        use std::cell::RefCell;
        use std::rc::Rc;

        thread_local! {
            static TARGET: RefCell<Option<(Rc<EditingDoc>, bool)>> = const {
                RefCell::new(None)
            };
            static RESULT: RefCell<Option<(ParagraphSavePlan, Arc<StoryState>)>> = const {
                RefCell::new(None)
            };
        }

        fn reenter() {
            ooxml_opc::progress::set_hook(None);
            STORY_FINGERPRINTS.with(|count| assert_eq!(count.get(), 1));
            let (doc, clear) = TARGET.with(|target| target.borrow().as_ref().unwrap().clone());
            let plan = doc.paragraph_save_plan();
            let state = Arc::clone(&doc.save_story_states.lock().unwrap().entries["body"].state);
            if clear {
                let media = doc.media_table();
                let mut cache = doc.save_story_states.lock().unwrap();
                cache.clear();
                cache.media = media;
            }
            RESULT.with(|result| *result.borrow_mut() = Some((plan, state)));
        }

        struct ResetHook;

        impl Drop for ResetHook {
            fn drop(&mut self) {
                ooxml_opc::progress::set_hook(None);
                TARGET.with(|target| *target.borrow_mut() = None);
                RESULT.with(|result| *result.borrow_mut() = None);
            }
        }

        let _reset = ResetHook;
        let body: String = (1..=ooxml_opc::progress::EVERY)
            .map(|id| {
                crate::engine::preview_fixture::paragraph(
                    id,
                    &crate::engine::preview_fixture::run("Seed"),
                )
            })
            .collect();
        let bytes = crate::engine::preview_fixture::document(&body);
        let doc = Rc::new(EditingDoc::new(41));
        crate::seed_from_docx(&doc, &bytes).unwrap();
        doc.paragraph_save_plan();
        doc.insert_text(
            &ctx(),
            Position::new("body", 0),
            "New ",
            FormatPolicy::Plain,
        )
        .unwrap();
        {
            let txn = doc.yrs_doc().transact();
            doc.committed_scan(&txn);
        }
        for clear in [false, true] {
            doc.save_story_states.lock().unwrap().clear();
            TARGET.with(|target| *target.borrow_mut() = Some((Rc::clone(&doc), clear)));
            STORY_FINGERPRINTS.with(|count| count.set(0));
            ooxml_opc::progress::set_hook(Some(reenter));
            let plan = doc.paragraph_save_plan();
            ooxml_opc::progress::set_hook(None);
            let (nested, state) = RESULT.with(|result| result.borrow_mut().take().unwrap());
            assert_eq!(plan, nested);
            {
                let cache = doc.save_story_states.lock().unwrap();
                if clear {
                    assert!(cache.entries.is_empty());
                } else {
                    assert!(Arc::ptr_eq(&state, &cache.entries["body"].state));
                }
            }
            save_plans_agree(&doc);
        }
    }

    #[test]
    fn duplicate_live_keys_use_full_save_states() {
        let doc = save_plan_doc();
        doc.insert_text(&ctx(), Position::new("body", 0), "x", FormatPolicy::Plain)
            .unwrap();
        doc.paragraph_save_plan();
        let revision = doc.story_revisions.lock().unwrap().stamped["body"];
        let key = {
            let cache = doc.save_story_states.lock().unwrap();
            let body = &cache.entries["body"].state;
            body.units
                .iter()
                .find(|unit| unit.segments.is_none())
                .unwrap()
                .key
                .clone()
                .unwrap()
        };
        {
            let mut txn = doc.yrs_doc().transact_mut();
            let header = story_ref(&txn, "hf:rIdHeader1").unwrap();
            let pilcrow = pilcrows(&header, &txn).remove(0).1;
            pilcrow.insert(&mut txn, PARA_ID, key);
        }
        assert_eq!(
            doc.story_revisions.lock().unwrap().stamped["body"],
            revision
        );
        doc.paragraph_save_plan();
        assert!(doc.save_story_states.lock().unwrap().entries.is_empty());
    }

    #[test]
    fn embed_payload_kind_and_media_changes_invalidate_save_states() {
        let session = save_seed_session();
        let doc = session.engine.doc();
        doc.insert_embed(
            &ctx(),
            Position::new("body", 0),
            "image",
            vec![("src".to_owned(), Any::from("media:0"))],
        )
        .unwrap();
        doc.install_media(save_plan_media(vec![1, 2, 3, 4]));
        save_plans_agree(doc);
        let before = story_states(doc)["body"].fingerprint;
        *doc.media.lock().unwrap() = Some(Arc::new(save_plan_media(vec![1, 2, 3, 5])));
        save_plans_agree(doc);
        assert_ne!(before, story_states(doc)["body"].fingerprint);
        for (key, value) in [
            ("horizontalRule", Any::Bool(true)),
            ("src", Any::from("data:image/png;base64,AQIDBQ==")),
            (KIND_KEY, Any::from("shape")),
        ] {
            let revision = doc.story_revisions.lock().unwrap().stamped["body"];
            {
                let mut txn = doc.yrs_doc().transact_mut();
                let story = story_ref(&txn, "body").unwrap();
                let embed = crate::ops::embed::embed_map_at(&story, &txn, 0).unwrap();
                embed.insert(&mut txn, key, value);
            }
            assert!(doc.story_revisions.lock().unwrap().stamped["body"] > revision);
            STORY_FINGERPRINTS.with(|count| count.set(0));
            doc.paragraph_save_plan();
            STORY_FINGERPRINTS.with(|count| assert_eq!(count.get(), 1));
            save_plans_agree(doc);
        }
    }

    #[test]
    fn side_map_comment_changes_invalidate_save_states_without_story_stamps() {
        let session = save_seed_session();
        let doc = session.engine.doc();
        save_plans_agree(doc);
        let revision = doc.story_revisions.lock().unwrap().stamped["body"];
        let mut before = story_states(doc)["body"].fingerprint;
        let comment = doc
            .add_comment(
                &[StoryRange::new("body", 0, 2)],
                "Ada",
                DATE,
                Any::from("hi"),
            )
            .unwrap();
        for ranges in [Some((0, 2)), Some((1, 3)), None] {
            if ranges != Some((0, 2)) {
                let mut txn = doc.yrs_doc().transact_mut();
                let comments = txn.get_map(crate::COMMENTS).unwrap();
                if let Some((start, end)) = ranges {
                    let story = story_ref(&txn, "body").unwrap();
                    let start = crate::sticky_positions::sticky_index(
                        &story,
                        &txn,
                        start,
                        yrs::Assoc::After,
                    )
                    .unwrap();
                    let end = crate::sticky_positions::sticky_index(
                        &story,
                        &txn,
                        end,
                        yrs::Assoc::Before,
                    )
                    .unwrap();
                    let Out::YMap(entry) = comments.get(&txn, &comment).unwrap() else {
                        unreachable!();
                    };
                    entry.insert(
                        &mut txn,
                        "anchors",
                        Any::Array(Arc::from([crate::anchor_value("body", &start, &end)])),
                    );
                } else {
                    comments.remove(&mut txn, &comment);
                }
            }
            assert_eq!(
                doc.story_revisions.lock().unwrap().stamped["body"],
                revision
            );
            STORY_FINGERPRINTS.with(|count| count.set(0));
            doc.paragraph_save_plan();
            STORY_FINGERPRINTS.with(|count| assert_eq!(count.get(), 1));
            let after = story_states(doc)["body"].fingerprint;
            assert_ne!(before, after);
            before = after;
            save_plans_agree(doc);
        }
    }

    #[test]
    fn save_states_track_roots_and_prune_removed_or_unstamped_stories() {
        let doc = save_plan_doc();
        doc.create_story("nested", "Child", "Normal", "left")
            .unwrap();
        let embed = || crate::RawOp::InsertEmbed {
            index: 0,
            kind: "blockSdt".to_owned(),
            payload: vec![("story".to_owned(), Any::from("nested"))],
            attrs: Default::default(),
        };
        doc.apply_raw_ops("body", vec![embed()], &ctx()).unwrap();
        save_plans_agree(&doc);
        let revision = doc.story_revisions.lock().unwrap().stamped["nested"];
        assert_eq!(story_states(&doc)["nested"].root, "body");
        doc.apply_raw_ops(
            "body",
            vec![crate::RawOp::Delete { index: 0, len: 1 }],
            &ctx(),
        )
        .unwrap();
        doc.apply_raw_ops("hf:rIdHeader1", vec![embed()], &ctx())
            .unwrap();
        assert_eq!(
            doc.story_revisions.lock().unwrap().stamped["nested"],
            revision
        );
        assert_eq!(story_states(&doc)["nested"].root, "hf:rIdHeader1");
        save_plans_agree(&doc);

        doc.keep_deleted();
        doc.delete_story("nested").unwrap();
        assert!(
            !doc.save_story_states
                .lock()
                .unwrap()
                .entries
                .contains_key("nested")
        );
        doc.paragraph_save_plan();
        doc.create_story("nested", "Replacement", "Normal", "left")
            .unwrap();
        save_plans_agree(&doc);
        doc.story_revisions.lock().unwrap().stamped.remove("nested");
        for _ in 0..2 {
            STORY_FINGERPRINTS.with(|count| count.set(0));
            doc.paragraph_save_plan();
            STORY_FINGERPRINTS.with(|count| assert_eq!(count.get(), 1));
            assert!(
                !doc.save_story_states
                    .lock()
                    .unwrap()
                    .entries
                    .contains_key("nested")
            );
        }
    }

    #[test]
    fn only_headers_missing_when_a_strict_document_was_filled_keep_their_bytes() {
        let header = "hf:rIdHeader1";
        let kept =
            |doc: &EditingDoc| doc.unread_headers(&doc.source_index().unwrap(), &story_states(doc));
        for strict in [true, false] {
            let mut parts = crate::seed::fixture::principal_parts();
            for (path, bytes) in &mut parts {
                if strict && path == "word/_rels/document.xml.rels" {
                    *bytes = String::from_utf8_lossy(bytes)
                        .replace(
                            "http://schemas.openxmlformats.org/officeDocument/2006/relationships/",
                            "http://purl.oclc.org/ooxml/officeDocument/relationships/",
                        )
                        .into_bytes();
                }
            }
            let bytes = ooxml_opc::rezip_parts(&parts).unwrap();
            let opened = || {
                let doc = EditingDoc::new(41);
                crate::seed_from_docx(&doc, &bytes).unwrap();
                assert!(story_states(&doc).contains_key(header));
                doc
            };
            let opener = opened();
            opener.delete_story(header).unwrap();
            assert!(kept(&opener).is_empty());
            for read in [true, false] {
                let filled = opened();
                if !read {
                    filled.delete_story(header).unwrap();
                }
                let peer = EditingDoc::new(43);
                peer.retain_source_docx(bytes.clone());
                peer.load_state_v1(&filled.encode_state_as_update_v1())
                    .unwrap();
                peer.note_headers_when_filled();
                assert_eq!(kept(&peer).is_empty(), read || !strict);
                if read {
                    peer.delete_story(header).unwrap();
                    assert!(kept(&peer).is_empty());
                }
            }
        }
    }

    #[test]
    fn removed_story_entries_release_cached_states_before_the_next_plan() {
        let doc = save_plan_doc();
        doc.create_story("transient", "Temporary", "Normal", "left")
            .unwrap();
        doc.paragraph_save_plan();
        assert!(
            doc.save_story_states
                .lock()
                .unwrap()
                .entries
                .contains_key("transient")
        );
        doc.delete_story("transient").unwrap();
        assert!(
            !doc.save_story_states
                .lock()
                .unwrap()
                .entries
                .contains_key("transient")
        );
    }

    #[test]
    fn budgeted_save_states_never_populate_the_story_cache() {
        let doc = save_plan_doc();
        {
            let txn = doc.yrs_doc().transact();
            assert!(story_states_within(&doc, &txn, Some(1)).is_none());
            assert!(doc.save_story_states.lock().unwrap().entries.is_empty());
            assert!(story_states_within(&doc, &txn, Some(usize::MAX)).is_some());
            assert!(doc.save_story_states.lock().unwrap().entries.is_empty());
        }
        doc.paragraph_save_plan();
        let txn = doc.yrs_doc().transact();
        assert!(story_states_within(&doc, &txn, Some(1)).is_none());
    }

    #[test]
    fn replacing_source_or_opening_state_drops_save_states() {
        let session = save_seed_session();
        let doc = session.engine.doc();
        let bytes = doc.source_index().unwrap().bytes();
        let resets: [fn(&EditingDoc); 4] = [
            EditingDoc::mark_seeded,
            EditingDoc::invalidate_projections,
            |doc: &EditingDoc| doc.rotate_version(0),
            |doc: &EditingDoc| doc.begin_opening(Some("reopened")),
        ];
        for reset in resets {
            doc.paragraph_save_plan();
            assert!(!doc.save_story_states.lock().unwrap().entries.is_empty());
            reset(doc);
            assert!(doc.save_story_states.lock().unwrap().entries.is_empty());
        }
        doc.paragraph_save_plan();
        doc.retain_source_docx(bytes.as_ref());
        assert!(doc.save_story_states.lock().unwrap().entries.is_empty());
        doc.paragraph_save_plan();
        doc.load_state_v1(&doc.encode_state_as_update_v1()).unwrap();
        assert!(doc.save_story_states.lock().unwrap().entries.is_empty());
        doc.paragraph_save_plan();
        let media = Arc::downgrade(&doc.media_table().unwrap());
        drop(session);
        assert!(media.upgrade().is_none());
    }

    #[test]
    fn priming_save_seed_states_preserves_the_plan_without_reseeding() {
        let primed = save_seed_session();
        let fallback = save_seed_session();
        let source = primed.engine.doc().source_index().unwrap();
        assert!(source.opened_under_own_digest());
        assert!(!source.seed_states_initialized());
        assert!(primed.prime_save_seed_states(u32::MAX, u32::MAX));
        assert!(primed.prime_save_seed_states(u32::MAX, u32::MAX));
        assert!(source.seed_states_initialized());
        assert!(
            primed
                .engine
                .doc()
                .save_story_states
                .lock()
                .unwrap()
                .entries
                .is_empty()
        );
        for session in [&primed, &fallback] {
            session
                .engine
                .doc()
                .insert_text(
                    &ctx(),
                    Position::new("body", 0),
                    "New ",
                    FormatPolicy::Plain,
                )
                .unwrap();
        }
        assert!(primed.prime_save_seed_states(u32::MAX, u32::MAX));
        let plan = primed.paragraph_save_plan().unwrap();
        assert_eq!(plan, fallback.paragraph_save_plan().unwrap());
        assert_eq!(source.reseed_calls.load(Ordering::Relaxed), 0);
        assert_eq!(
            fallback
                .engine
                .doc()
                .source_index()
                .unwrap()
                .reseed_calls
                .load(Ordering::Relaxed),
            1
        );
        let plan: serde_json::Value = serde_json::from_str(&plan).unwrap();
        assert_eq!(plan["splicedParts"][0]["changed"], serde_json::json!([0]));
    }

    #[test]
    fn priming_after_an_edit_declines_without_reseeding() {
        let session = save_seed_session();
        let expected = save_seed_session();
        assert!(expected.prime_save_seed_states(u32::MAX, u32::MAX));
        for session in [&session, &expected] {
            session
                .engine
                .doc()
                .insert_text(
                    &ctx(),
                    Position::new("body", 0),
                    "New ",
                    FormatPolicy::Plain,
                )
                .unwrap();
        }
        let source = session.engine.doc().source_index().unwrap();
        assert!(!session.prime_save_seed_states(u32::MAX, u32::MAX));
        assert!(!source.seed_states_initialized());
        assert_eq!(source.reseed_calls.load(Ordering::Relaxed), 0);
        assert_eq!(
            session.paragraph_save_plan().unwrap(),
            expected.paragraph_save_plan().unwrap()
        );
        assert_eq!(source.reseed_calls.load(Ordering::Relaxed), 1);
        assert!(session.prime_save_seed_states(u32::MAX, u32::MAX));
    }

    #[test]
    fn priming_declines_past_the_paragraph_or_inflated_budget() {
        let session = save_seed_session();
        let doc = session.engine.doc();
        let source = doc.source_index().unwrap();
        let paragraphs = {
            let txn = doc.yrs_doc().transact();
            doc.committed_scan(&txn).pilcrows.len() as u32
        };
        let packed = source.bytes().as_ref().len() as u32;
        let package = ooxml_opc::RetainedPackage::from_bytes(source.bytes()).unwrap();
        let inflated = package.parts().map(|(_, size)| size).sum::<u64>() as u32;
        let size = packed.max(inflated);
        assert!(paragraphs > 0 && size > 0);
        assert!(!session.prime_save_seed_states(paragraphs - 1, u32::MAX));
        assert!(!session.prime_save_seed_states(u32::MAX, size - 1));
        assert!(!source.seed_states_initialized());
        assert!(session.prime_save_seed_states(paragraphs, size));
        assert!(source.seed_states_initialized());
        assert_eq!(source.reseed_calls.load(Ordering::Relaxed), 0);
    }

    fn prime_at_product_caps(doc: &EditingDoc) -> bool {
        doc.prime_save_seed_states(SAVE_SEED_MAX_PARAGRAPHS, SAVE_SEED_MAX_INFLATED_BYTES)
    }

    fn assert_primed_edit_plans_without_reseed(doc: &EditingDoc) {
        assert!(doc.unchanged_since_seeded());
        assert!(prime_at_product_caps(doc));
        let source = doc.source_index().unwrap();
        assert!(source.seed_states_initialized());
        doc.insert_text(
            &ctx(),
            Position::new("body", 0),
            "New ",
            FormatPolicy::Plain,
        )
        .unwrap();
        doc.paragraph_save_plan();
        assert_eq!(source.reseed_calls.load(Ordering::Relaxed), 0);
    }

    #[test]
    fn a_crate_seed_with_generation_primes_and_plans_an_edit_without_reseeding() {
        let bytes = ooxml_opc::rezip_parts(&crate::seed::fixture::principal_parts()).unwrap();
        let doc = EditingDoc::new(41);
        crate::seed_from_docx_with_generation(&doc, &bytes, "crate").unwrap();
        assert_primed_edit_plans_without_reseed(&doc);
    }

    #[test]
    fn a_crate_seed_primes_and_plans_an_edit_without_reseeding() {
        assert_primed_edit_plans_without_reseed(&save_plan_doc());
    }

    #[test]
    fn a_crate_seed_primes_at_the_paragraph_cap_and_reseeds_once_past_it() {
        use crate::seed::fixture;
        for (paragraphs, primes) in [
            (SAVE_SEED_MAX_PARAGRAPHS, true),
            (SAVE_SEED_MAX_PARAGRAPHS + 1, false),
        ] {
            let body: String = (0..paragraphs)
                .map(|index| {
                    fixture::para(
                        &format!("{:08X}", 0x0100_0000 + index),
                        &fixture::run(&format!("Paragraph {index}")),
                    )
                })
                .collect();
            let doc = EditingDoc::new(41);
            let bytes = fixture::Package::new(&body).bytes();
            crate::seed_from_docx(&doc, &bytes).unwrap();
            let source = doc.source_index().unwrap();
            {
                let txn = doc.yrs_doc().transact();
                assert_eq!(doc.committed_scan(&txn).pilcrows.len() as u32, paragraphs);
            }
            assert!(doc.unchanged_since_seeded(), "{paragraphs}");
            assert_eq!(prime_at_product_caps(&doc), primes, "{paragraphs}");
            doc.insert_text(
                &ctx(),
                Position::new("body", 0),
                "New ",
                FormatPolicy::Plain,
            )
            .unwrap();
            doc.paragraph_save_plan();
            assert_eq!(
                source.reseed_calls.load(Ordering::Relaxed),
                usize::from(!primes),
                "{paragraphs}"
            );
        }
    }

    fn principal_session() -> crate::session::EditSessionCore {
        let bytes = ooxml_opc::rezip_parts(&crate::seed::fixture::principal_parts()).unwrap();
        let session =
            crate::session::EditSessionCore::new(41, crate::session::Host::deterministic());
        session.open_docx(&bytes, true, None, None).unwrap();
        session
    }

    fn assert_same_seed_states(left: &SourceIndex, right: &SourceIndex) {
        let (left, right) = (left.seed_states(), right.seed_states());
        assert_eq!(left.len(), right.len());
        for (story, was) in right {
            let is = &left[story];
            assert!(
                was.root == is.root
                    && was.fingerprint == is.fingerprint
                    && was.comments == is.comments
                    && was.units == is.units,
                "{story}"
            );
        }
    }

    #[test]
    fn sliced_priming_records_the_one_shot_seed_states() {
        let whole = principal_session();
        assert!(whole.prime_save_seed_states(u32::MAX, u32::MAX));
        let whole_source = whole.engine.doc().source_index().unwrap();
        for max_bytes in [1, 64, 4096] {
            let sliced = principal_session();
            let doc = sliced.engine.doc();
            let mut slices = 0;
            loop {
                match doc.prime_save_seed_states_slice(u32::MAX, u32::MAX, max_bytes) {
                    PrimeSlice::Pending => slices += 1,
                    PrimeSlice::Known => break,
                    PrimeSlice::Declined => panic!("declined at {max_bytes}"),
                }
            }
            if max_bytes < 4096 {
                assert!(slices > 1, "{max_bytes}");
            }
            assert!(doc.prime_progress.lock().unwrap().is_none());
            let source = doc.source_index().unwrap();
            assert_eq!(source.reseed_calls.load(Ordering::Relaxed), 0);
            assert_same_seed_states(&source, &whole_source);
            assert_eq!(
                sliced.paragraph_save_plan().unwrap(),
                whole.paragraph_save_plan().unwrap()
            );
        }
    }

    #[test]
    fn a_commit_between_prime_slices_declines_and_keeps_the_fallback() {
        let session = principal_session();
        let expected = principal_session();
        let doc = session.engine.doc();
        assert_eq!(
            doc.prime_save_seed_states_slice(u32::MAX, u32::MAX, 1),
            PrimeSlice::Pending
        );
        for session in [&session, &expected] {
            session
                .engine
                .doc()
                .insert_text(
                    &ctx(),
                    Position::new("body", 0),
                    "New ",
                    FormatPolicy::Plain,
                )
                .unwrap();
        }
        assert_eq!(
            doc.prime_save_seed_states_slice(u32::MAX, u32::MAX, 1),
            PrimeSlice::Declined
        );
        assert!(doc.prime_progress.lock().unwrap().is_none());
        let source = doc.source_index().unwrap();
        assert!(!source.seed_states_initialized());
        assert_eq!(
            session.paragraph_save_plan().unwrap(),
            expected.paragraph_save_plan().unwrap()
        );
    }

    fn bytes_session(bytes: &[u8]) -> crate::session::EditSessionCore {
        let session =
            crate::session::EditSessionCore::new(41, crate::session::Host::deterministic());
        session.open_docx(bytes, true, None, None).unwrap();
        session
    }

    fn commented(id: u32, text: &str) -> String {
        format!(
            r#"<w:commentRangeStart w:id="{id}"/>{}<w:commentRangeEnd w:id="{id}"/><w:r><w:commentReference w:id="{id}"/></w:r>"#,
            crate::seed::fixture::run(text)
        )
    }

    fn commented_docx(body: &str, comments: u32) -> Vec<u8> {
        use crate::seed::fixture;
        let remarks: String = (1..=comments)
            .map(|id| {
                format!(
                    r#"<w:comment w:id="{id}" w:author="Ann" w:date="2026-01-04T00:00:00Z">{}</w:comment>"#,
                    fixture::para(&format!("{:08X}", 0x3000_0000 + id), &fixture::run("Remark"))
                )
            })
            .collect();
        fixture::Package::new(body)
            .rel("rIdImage", "image", "media/image1.png")
            .part(
                "comments.xml",
                "rIdComments",
                "comments",
                "comments",
                &format!(
                    r#"<w:comments {}>{remarks}</w:comments>"#,
                    fixture::namespaces()
                ),
            )
            .bytes()
    }

    #[test]
    fn native_save_routes_a_single_text_patch_before_unchanged_comments() {
        use crate::seed::fixture;
        for replacement in ["a", "Łódź", "😀", "o\u{0307}", "x\u{00a0}y"] {
            let body = format!(
                "{}{}",
                fixture::para(
                    "10000001",
                    r#"<w:r><w:t xml:space="preserve">Copper</w:t></w:r>"#
                ),
                fixture::para("10000002", &commented(1, "Silver"))
            );
            let bytes = commented_docx(&body, 1);
            let session = bytes_session(&bytes);
            let doc = session.engine.doc();
            doc.delete_range(&ctx(), StoryRange::new("body", 1, 2))
                .unwrap();
            doc.insert_text(
                &ctx(),
                Position::new("body", 1),
                replacement,
                FormatPolicy::Inherit,
            )
            .unwrap();
            let saved = doc.save_docx().unwrap();
            assert_eq!(saved.report.changed_parts, ["word/document.xml"]);
            let xml = |bytes: &[u8]| {
                String::from_utf8(
                    ooxml_opc::unzip_parts(bytes)
                        .unwrap()
                        .into_iter()
                        .find(|(part, _)| part == "word/document.xml")
                        .unwrap()
                        .1,
                )
                .unwrap()
            };
            assert_eq!(
                xml(&saved.bytes).replacen(&format!("C{replacement}pper"), "Copper", 1),
                xml(&bytes)
            );
            doc.insert_text(
                &ctx(),
                Position::new("body", 8 + replacement.encode_utf16().count() as u32),
                "extra ",
                FormatPolicy::Inherit,
            )
            .unwrap();
            assert!(doc.save_docx().is_err());
        }
    }

    #[test]
    fn a_primed_native_save_keeps_comments_and_refuses_what_a_patch_cannot_keep() {
        use crate::save::session::{SessionSaveError, Unsupported};
        use crate::seed::fixture;
        let tab = r#"<w:ptab w:relativeTo="margin" w:alignment="right" w:leader="none"/>"#;
        for extra in ["", tab] {
            let body = format!(
                "{}{}",
                fixture::para("10000001", &format!("<w:r><w:t>Copper</w:t>{extra}</w:r>")),
                fixture::para("10000002", &commented(1, "Silver"))
            );
            for primed in [false, true] {
                let session = bytes_session(&commented_docx(&body, 1));
                let doc = session.engine.doc();
                if primed {
                    assert!(doc.prime_save_seed_states(4096, 16 * 1024 * 1024));
                }
                doc.insert_text(&ctx(), Position::new("body", 3), "X", FormatPolicy::Inherit)
                    .unwrap();
                for _ in 0..2 {
                    let saved = doc.save_docx();
                    if extra.is_empty() {
                        assert_eq!(saved.unwrap().report.changed_parts, ["word/document.xml"]);
                    } else {
                        assert!(matches!(
                            saved,
                            Err(SessionSaveError::Unsupported(Unsupported::Comments))
                        ));
                    }
                }
                let calls = doc
                    .source_index()
                    .unwrap()
                    .reseed_calls
                    .load(Ordering::Relaxed);
                assert_eq!(calls, 1);
            }
        }
    }

    #[test]
    fn a_native_save_refuses_text_inside_a_comment_that_starts_in_a_table() {
        use crate::save::session::{SessionSaveError, Unsupported};
        use crate::seed::fixture::{para, run};
        let table = |cell: &str| {
            format!(
                r#"<w:tbl><w:tblPr/><w:tblGrid><w:gridCol w:w="2400"/></w:tblGrid><w:tr><w:tc>{}</w:tc></w:tr></w:tbl>"#,
                para("10000009", cell)
            )
        };
        let end = |id: u32| {
            format!(
                r#"<w:commentRangeEnd w:id="{id}"/><w:r><w:commentReference w:id="{id}"/></w:r>"#
            )
        };
        let start = |id: u32| format!(r#"<w:commentRangeStart w:id="{id}"/>"#);
        let body = format!(
            "{}{}{}",
            table(&(start(1) + &run("Cell"))),
            para("10000001", &run("Copper")),
            para("10000002", &(start(2) + &run("Silver") + &end(1) + &end(2)))
        );
        let session = bytes_session(&commented_docx(&body, 2));
        let doc = session.engine.doc();
        // The table takes one place ahead of the line.
        doc.insert_text(&ctx(), Position::new("body", 3), "X", FormatPolicy::Inherit)
            .unwrap();
        let lines = doc.paragraphs("body").unwrap();
        assert!(lines.iter().any(|line| line.text.ends_with("CoXpper")));
        assert!(matches!(
            doc.save_docx(),
            Err(SessionSaveError::Unsupported(Unsupported::Comments))
        ));
    }

    #[test]
    fn a_native_save_beside_comments_needs_a_session_that_saw_them_written() {
        use crate::save::session::{SessionSaveError, Unsupported};
        use crate::seed::fixture::{para, run};
        let body = para("10000001", &run("Copper"))
            + &para("10000002", &commented(1, "Silver"))
            + &para("10000003", &commented(2, "Violet"));
        let bytes = commented_docx(&body, 2);
        let typed = |doc: &EditingDoc| {
            doc.insert_text(&ctx(), Position::new("body", 3), "X", FormatPolicy::Inherit)
                .unwrap();
            doc.save_docx()
        };
        // The values a comment holds until somebody writes one, so nothing in the state tells.
        for (key, value) in [("done", Any::from(false)), ("body", Any::Null)] {
            let first = bytes_session(&bytes);
            {
                let mut txn = first.engine.doc().yrs_doc().transact_mut();
                let comments = txn.get_map(crate::COMMENTS).unwrap();
                let comment = comments.get(&txn, "1").unwrap().cast::<MapRef>().unwrap();
                comment.insert(&mut txn, key, value);
            }
            let second =
                crate::session::EditSessionCore::new(42, crate::session::Host::deterministic());
            second.open_docx(&bytes, false, None, None).unwrap();
            second
                .load(&first.engine.doc().encode_state_as_update_v1())
                .unwrap();
            for doc in [first.engine.doc(), second.engine.doc()] {
                assert!(
                    matches!(
                        typed(doc),
                        Err(SessionSaveError::Unsupported(Unsupported::Comments))
                    ),
                    "{key}"
                );
            }
        }
        assert!(typed(bytes_session(&bytes).engine.doc()).is_ok());
    }

    #[test]
    fn a_native_save_takes_a_letter_typed_like_the_text_beside_it() {
        use crate::seed::fixture::para;
        let bold = r#"<w:rPr><w:b/><w:color w:val="FF0000"/><w:sz w:val="28"/></w:rPr>"#;
        let line = format!("<w:r>{bold}<w:t>Copper</w:t></w:r><w:r><w:t>lantern</w:t></w:r>");
        let bytes = commented_docx(
            &(para("10000001", &line) + &para("10000002", &commented(1, "Silver"))),
            1,
        );
        for at in [0, 3, 6, 9, 13] {
            for formatted in [false, true] {
                let session = bytes_session(&bytes);
                let doc = session.engine.doc();
                let format = if formatted {
                    FormatPolicy::Explicit([("italic".to_owned(), Any::from(true))].into())
                } else {
                    FormatPolicy::Inherit
                };
                doc.insert_text(&ctx(), Position::new("body", at), "X", format)
                    .unwrap();
                assert_eq!(doc.save_docx().is_ok(), !formatted, "{at}");
            }
        }
    }

    #[test]
    fn native_field_text_edit_retains_the_later_comment() {
        use crate::seed::fixture;
        let field = r#"<w:r><w:fldChar w:fldCharType="begin"/></w:r><w:r><w:instrText xml:space="preserve"> MERGEFIELD Silver </w:instrText></w:r><w:r><w:fldChar w:fldCharType="separate"/></w:r><w:r><w:t>Silver</w:t></w:r><w:r><w:fldChar w:fldCharType="end"/></w:r>"#;
        let entry = format!("{field}<w:r><w:t>Copper</w:t></w:r>{field}");
        for replacement in ["a", "Łódź", "😀", "o\u{0307}", "x\u{00a0}y"] {
            let body = format!(
                "{}{}",
                fixture::para("10000001", &entry),
                fixture::para("10000002", &commented(1, "Violet"))
            );
            let bytes = commented_docx(&body, 1);
            let session = bytes_session(&bytes);
            let doc = session.engine.doc();
            doc.delete_range(&ctx(), StoryRange::new("body", 2, 3))
                .unwrap();
            doc.insert_text(
                &ctx(),
                Position::new("body", 2),
                replacement,
                FormatPolicy::Inherit,
            )
            .unwrap();
            let saved = doc.save_docx().unwrap();
            assert_eq!(saved.report.changed_parts, ["word/document.xml"]);
            let xml = |bytes: &[u8]| {
                String::from_utf8(
                    ooxml_opc::unzip_parts(bytes)
                        .unwrap()
                        .into_iter()
                        .find(|(part, _)| part == "word/document.xml")
                        .unwrap()
                        .1,
                )
                .unwrap()
            };
            assert_eq!(
                xml(&saved.bytes).replacen(&format!("C{replacement}pper"), "Copper", 1),
                xml(&bytes)
            );
            doc.insert_text(
                &ctx(),
                Position::new("body", 10 + replacement.encode_utf16().count() as u32),
                "extra ",
                FormatPolicy::Inherit,
            )
            .unwrap();
            assert!(doc.save_docx().is_err());
        }
    }

    fn multi_chunk_docx() -> Vec<u8> {
        use crate::seed::fixture;
        let control = |id: i32, content: &str| {
            format!(
                r#"<w:sdt><w:sdtPr><w:id w:val="{id}"/></w:sdtPr><w:sdtContent>{content}</w:sdtContent></w:sdt>"#
            )
        };
        let table = format!(
            r#"<w:tbl><w:tblPr><w:tblW w:w="0" w:type="auto"/></w:tblPr><w:tblGrid><w:gridCol w:w="2000"/><w:gridCol w:w="2000"/></w:tblGrid><w:tr><w:tc><w:tcPr/>{}</w:tc><w:tc><w:tcPr/>{}{}</w:tc></w:tr></w:tbl>"#,
            fixture::para("20000001", &commented(2, "Commented cell")),
            control(
                -601,
                &format!(
                    "{}{}",
                    control(
                        -602,
                        &fixture::para("20000002", &commented(3, "Nested control"))
                    ),
                    fixture::para("20000004", &fixture::run("Outer control"))
                )
            ),
            fixture::para("20000003", &fixture::run("After the controls")),
        );
        let mut body = format!(
            "{}{table}",
            fixture::para("10000001", &commented(1, "Commented body"))
        );
        for index in 0..1500u32 {
            body.push_str(&fixture::para(
                &format!("{:08X}", 0x0100_0000 + index),
                &fixture::run(&format!("Paragraph {index} of the long body")),
            ));
        }
        body.push_str(&fixture::para(
            "10000002",
            &format!(
                "{}{}",
                fixture::run("Picture: "),
                fixture::image("rIdImage", "Picture")
            ),
        ));
        commented_docx(&body, 3)
    }

    fn prime_in_slices(
        doc: &EditingDoc,
        max_inflated_bytes: u32,
        max_bytes: u32,
        segments_per_slice: usize,
    ) -> (PrimeSlice, usize) {
        let mut slices = 0;
        loop {
            match doc.prime_save_seed_states_slice_with(
                u32::MAX,
                max_inflated_bytes,
                max_bytes,
                segments_per_slice,
            ) {
                PrimeSlice::Pending => slices += 1,
                outcome => return (outcome, slices),
            }
        }
    }

    #[test]
    fn sliced_priming_matches_one_shot_on_a_multi_chunk_body_with_media_and_comments() {
        let bytes = multi_chunk_docx();
        let whole = bytes_session(&bytes);
        assert!(whole.prime_save_seed_states(u32::MAX, u32::MAX));
        let whole_source = whole.engine.doc().source_index().unwrap();
        assert!(whole_source.seed_states().len() >= 4);
        for max_bytes in [1, 64, 4096, 65536] {
            let sliced = bytes_session(&bytes);
            let doc = sliced.engine.doc();
            let mut slices = 0;
            loop {
                match doc.prime_save_seed_states_slice(u32::MAX, u32::MAX, max_bytes) {
                    PrimeSlice::Pending => slices += 1,
                    PrimeSlice::Known => break,
                    PrimeSlice::Declined => panic!("declined at {max_bytes}"),
                }
            }
            assert!(slices > 1, "{max_bytes}");
            assert!(doc.prime_progress.lock().unwrap().is_none());
            let source = doc.source_index().unwrap();
            assert_eq!(source.reseed_calls.load(Ordering::Relaxed), 0);
            assert_same_seed_states(&source, &whole_source);
            assert_eq!(
                sliced.paragraph_save_plan().unwrap(),
                whole.paragraph_save_plan().unwrap()
            );
        }
    }

    fn one_shot_prime_cost(bytes: &[u8]) -> u64 {
        let whole = bytes_session(bytes);
        assert!(whole.prime_save_seed_states(u32::MAX, u32::MAX));
        whole.engine.doc().prime_last_slice_cost()
    }

    /// The cost each story slice of a sliced prime charged, the last one answering `Known`.
    fn story_slice_costs(doc: &EditingDoc, max_bytes: u32) -> Vec<u64> {
        assert_eq!(doc.prime_last_slice_cost(), 0);
        let mut setup = 0;
        while prime_phase(doc) != Some(PrimePhase::Stories) {
            assert_eq!(
                doc.prime_save_seed_states_slice(u32::MAX, u32::MAX, max_bytes),
                PrimeSlice::Pending,
                "setup slice {setup} at {max_bytes}"
            );
            assert_eq!(doc.prime_last_slice_cost(), 0, "setup slice {setup}");
            setup += 1;
        }
        assert!(setup >= 3, "{setup}");
        let mut costs = Vec::new();
        loop {
            let outcome = doc.prime_save_seed_states_slice(u32::MAX, u32::MAX, max_bytes);
            costs.push(doc.prime_last_slice_cost());
            match outcome {
                PrimeSlice::Pending => {
                    let slice = costs.len();
                    assert!(costs[slice - 1] > 0, "slice {slice} at {max_bytes}");
                }
                PrimeSlice::Known => break,
                PrimeSlice::Declined => panic!("declined at {max_bytes}"),
            }
        }
        assert_eq!(
            doc.prime_save_seed_states_slice(u32::MAX, u32::MAX, max_bytes),
            PrimeSlice::Known
        );
        assert_eq!(doc.prime_last_slice_cost(), 0);
        costs
    }

    #[test]
    fn prime_last_slice_cost_reports_what_each_slice_charged() {
        let bytes = multi_chunk_docx();
        let all = one_shot_prime_cost(&bytes);
        assert!(all > 0);
        for max_bytes in [1u32, 4096] {
            let session = bytes_session(&bytes);
            let costs = story_slice_costs(session.engine.doc(), max_bytes);
            assert!(costs.len() > 2, "{} at {max_bytes}", costs.len());
            assert_eq!(costs.iter().sum::<u64>(), all, "{max_bytes}");
        }
    }

    #[test]
    fn a_prime_slice_reports_its_overshoot_past_max_bytes() {
        let bytes = multi_chunk_docx();
        let session = bytes_session(&bytes);
        let costs = story_slice_costs(session.engine.doc(), 1);
        assert!(costs.iter().all(|&cost| cost > 1 || cost == 0), "{costs:?}");
        assert!(
            costs.iter().any(|&cost| cost > PRIME_STORY_COST as u64),
            "{costs:?}"
        );
    }

    #[test]
    fn priming_many_tiny_stories_charges_story_cost_in_bounded_slices() {
        use crate::seed::fixture;
        let nested = 60u32;
        let mut body = fixture::para("10000001", &commented(1, "Body"));
        let mut rows = String::new();
        for index in 0..nested {
            body.push_str(&format!(
                r#"<w:sdt><w:sdtPr><w:id w:val="{}"/></w:sdtPr><w:sdtContent>{}</w:sdtContent></w:sdt>"#,
                -1000 - index as i32,
                fixture::para(&format!("{:08X}", 0x0200_0000 + index), &fixture::run("C"))
            ));
            rows.push_str(&format!(
                r#"<w:tr><w:tc><w:tcPr/>{}</w:tc></w:tr>"#,
                fixture::para(&format!("{:08X}", 0x0300_0000 + index), &fixture::run("C"))
            ));
        }
        body.push_str(&format!(
            r#"<w:tbl><w:tblPr><w:tblW w:w="0" w:type="auto"/></w:tblPr><w:tblGrid><w:gridCol w:w="2000"/></w:tblGrid>{rows}</w:tbl>"#
        ));
        body.push_str(&fixture::para("10000002", &fixture::run("After")));
        let bytes = commented_docx(&body, 1);
        let whole = bytes_session(&bytes);
        assert!(whole.prime_save_seed_states(u32::MAX, u32::MAX));
        let source = whole.engine.doc().source_index().unwrap();
        let stories = source.seed_states().len() as u64;
        assert!(stories > u64::from(nested), "{stories}");
        let all = whole.engine.doc().prime_last_slice_cost();
        assert!(all >= stories * PRIME_STORY_COST as u64, "{all}");
        for max_bytes in [2048u32, 4096] {
            let session = bytes_session(&bytes);
            let costs = story_slice_costs(session.engine.doc(), max_bytes);
            assert_eq!(costs.iter().sum::<u64>(), all, "{max_bytes}");
            let bound = all.div_ceil(u64::from(max_bytes)) + 2;
            assert!(costs.len() as u64 <= bound, "{} > {bound}", costs.len());
        }
    }

    const WIDE_BUDGET: u32 = 1 << 30;

    /// One prime slice: its outcome, the cost it reported and what it spent of `max_bytes`.
    fn charged_slice(
        doc: &EditingDoc,
        paragraphs: u32,
        inflated: u32,
        max_bytes: u32,
        segments_per_slice: usize,
    ) -> (PrimeSlice, u64, u64) {
        let outcome = doc.prime_save_seed_states_slice_with(
            paragraphs,
            inflated,
            max_bytes,
            segments_per_slice,
        );
        let left = doc.prime_last_slice_left.load(Ordering::Relaxed);
        (
            outcome,
            doc.prime_last_slice_cost(),
            u64::from(max_bytes) - left,
        )
    }

    /// The story the prime is part way through, and what it charged so far.
    fn current_charge(doc: &EditingDoc) -> Option<(String, u64)> {
        let progress = doc.prime_progress.lock().unwrap();
        let (story, fingerprint) = progress.as_ref()?.current.as_ref()?;
        Some((story.clone(), fingerprint.charged))
    }

    fn unscanned_session(bytes: &[u8]) -> crate::session::EditSessionCore {
        let session = bytes_session(bytes);
        *session.engine.doc().scan_cache.0.lock().unwrap() = None;
        session
    }

    fn prime_to_stories(doc: &EditingDoc, max_bytes: u32, segments_per_slice: usize) {
        while prime_phase(doc) != Some(PrimePhase::Stories) {
            let slice = charged_slice(doc, u32::MAX, u32::MAX, max_bytes, segments_per_slice);
            assert_eq!(slice, (PrimeSlice::Pending, 0, 0));
        }
    }

    #[test]
    fn a_scan_slice_reports_the_nothing_it_charges() {
        let session = unscanned_session(&multi_chunk_docx());
        let doc = session.engine.doc();
        let start = charged_slice(doc, u32::MAX, u32::MAX, WIDE_BUDGET, 7);
        assert_eq!(start, (PrimeSlice::Pending, 0, 0));
        let mut scan_slices = 0;
        while prime_phase(doc) == Some(PrimePhase::Scan) {
            let slice = charged_slice(doc, u32::MAX, u32::MAX, WIDE_BUDGET, 7);
            assert_eq!(
                slice,
                (PrimeSlice::Pending, 0, 0),
                "scan slice {scan_slices}"
            );
            scan_slices += 1;
        }
        assert!(scan_slices > 1, "{scan_slices}");
        assert_eq!(prime_phase(doc), Some(PrimePhase::Anchors));
    }

    #[test]
    fn the_anchors_slice_reports_the_nothing_it_charges() {
        let session = unscanned_session(&multi_chunk_docx());
        let doc = session.engine.doc();
        while prime_phase(doc) != Some(PrimePhase::Anchors) {
            let slice = charged_slice(doc, u32::MAX, u32::MAX, WIDE_BUDGET, 7);
            assert_eq!(slice.0, PrimeSlice::Pending);
        }
        let anchors = charged_slice(doc, u32::MAX, u32::MAX, WIDE_BUDGET, 7);
        assert_eq!(anchors, (PrimeSlice::Pending, 0, 0));
        assert_eq!(prime_phase(doc), Some(PrimePhase::Stories));
    }

    #[test]
    fn a_story_start_slice_reports_the_story_cost_it_charged() {
        let session = bytes_session(&multi_chunk_docx());
        let doc = session.engine.doc();
        prime_to_stories(doc, WIDE_BUDGET, 7);
        let mut starts = 0;
        loop {
            let (outcome, reported, spent) = charged_slice(doc, u32::MAX, u32::MAX, WIDE_BUDGET, 7);
            assert_eq!(reported, spent);
            match outcome {
                PrimeSlice::Pending => {
                    let started = current_charge(doc);
                    assert!(started.as_ref().is_some_and(|(_, charged)| *charged == 0));
                    assert!(reported >= PRIME_STORY_COST as u64, "{reported}");
                    starts += 1;
                }
                PrimeSlice::Known => break,
                PrimeSlice::Declined => panic!("declined"),
            }
        }
        assert!(starts > 0, "{starts}");
    }

    #[test]
    fn a_partial_story_slice_reports_what_its_story_charged() {
        let max_bytes = 4096u32;
        let session = bytes_session(&multi_chunk_docx());
        let doc = session.engine.doc();
        prime_to_stories(doc, max_bytes, 512);
        let mut partials = 0;
        loop {
            let before = current_charge(doc);
            let (outcome, reported, spent) = charged_slice(doc, u32::MAX, u32::MAX, max_bytes, 512);
            let after = current_charge(doc);
            if outcome == PrimeSlice::Pending
                && let (Some((was, from)), Some((is, to))) = (&before, &after)
                && was == is
                && to > from
            {
                assert_eq!(reported, to - from, "{was}");
                assert!(reported >= u64::from(max_bytes), "{reported}");
                assert_eq!(spent, u64::from(max_bytes));
                partials += 1;
            }
            match outcome {
                PrimeSlice::Pending => assert!(reported > 0),
                PrimeSlice::Known => break,
                PrimeSlice::Declined => panic!("declined"),
            }
        }
        assert!(partials > 1, "{partials}");
    }

    #[test]
    fn a_story_finishing_slice_reports_what_it_charged() {
        let bytes = multi_chunk_docx();
        let session = bytes_session(&bytes);
        let doc = session.engine.doc();
        prime_to_stories(doc, WIDE_BUDGET, 512);
        let mut total = 0;
        loop {
            let (outcome, reported, spent) =
                charged_slice(doc, u32::MAX, u32::MAX, WIDE_BUDGET, 512);
            assert_eq!(reported, spent);
            total += reported;
            match outcome {
                PrimeSlice::Pending => {}
                PrimeSlice::Known => {
                    assert!(reported > 0);
                    break;
                }
                PrimeSlice::Declined => panic!("declined"),
            }
        }
        assert_eq!(total, one_shot_prime_cost(&bytes));
    }

    #[test]
    fn a_known_slice_reports_the_nothing_it_charges() {
        let session = bytes_session(&multi_chunk_docx());
        let doc = session.engine.doc();
        assert!(session.prime_save_seed_states(u32::MAX, u32::MAX));
        assert!(doc.prime_last_slice_cost() > 0);
        let known = charged_slice(doc, u32::MAX, u32::MAX, WIDE_BUDGET, 512);
        assert_eq!(known, (PrimeSlice::Known, 0, 0));
    }

    #[test]
    fn a_prime_slice_that_gives_up_mid_story_reports_what_it_hashed() {
        use crate::seed::fixture;
        let text: String = (0..40u32)
            .map(|index| {
                fixture::para(
                    &format!("{:08X}", 0x0400_0000 + index),
                    &fixture::run(&format!("Text paragraph {index} before the pictures")),
                )
            })
            .collect();
        let pictures: String = (0..10u32)
            .map(|index| {
                fixture::para(
                    &format!("{:08X}", 0x0500_0000 + index),
                    &fixture::image("rIdImage", "Picture"),
                )
            })
            .collect();
        let package = |body: &str| {
            let mut parts = fixture::Package::new(body)
                .rel("rIdImage", "image", "media/image1.png")
                .parts();
            for (name, bytes) in &mut parts {
                if name == "word/media/image1.png" {
                    bytes.resize(200_000, 0);
                }
            }
            ooxml_opc::rezip_parts(&parts).unwrap()
        };
        let text_only = one_shot_prime_cost(&package(&text));
        let bytes = package(&format!("{text}{pictures}"));
        let session = bytes_session(&bytes);
        let doc = session.engine.doc();
        let source = doc.source_index().unwrap();
        let packed = source.bytes().as_ref().len() as u64;
        let opened = ooxml_opc::RetainedPackage::from_bytes(source.bytes()).unwrap();
        let inflated = opened.parts().map(|(_, size)| size).sum::<u64>();
        let size = u32::try_from(packed.max(inflated)).unwrap();
        loop {
            let slice = charged_slice(doc, u32::MAX, size, WIDE_BUDGET, 1);
            assert_eq!(slice, (PrimeSlice::Pending, 0, 0));
            if prime_phase(doc) == Some(PrimePhase::Stories) {
                break;
            }
        }
        let story = PRIME_STORY_COST as u64;
        let start = charged_slice(doc, u32::MAX, size, WIDE_BUDGET, 1);
        assert_eq!(start, (PrimeSlice::Pending, story, story));
        assert_eq!(current_charge(doc), Some(("body".to_owned(), 0)));
        let (outcome, reported, spent) = charged_slice(doc, u32::MAX, size, WIDE_BUDGET, 1);
        assert_eq!(outcome, PrimeSlice::Declined);
        assert_eq!(reported, spent);
        assert_eq!(reported, text_only - story);
        assert!(doc.prime_progress.lock().unwrap().is_none());
        assert!(!source.seed_states_initialized());
    }

    #[test]
    fn a_declined_slice_reports_what_it_charged() {
        let bytes = multi_chunk_docx();
        let session = bytes_session(&bytes);
        let declined = charged_slice(session.engine.doc(), u32::MAX, 1, WIDE_BUDGET, 512);
        assert_eq!(declined, (PrimeSlice::Declined, 0, 0));
        let session = unscanned_session(&bytes);
        let doc = session.engine.doc();
        loop {
            let (outcome, reported, spent) = charged_slice(doc, 1, u32::MAX, WIDE_BUDGET, 7);
            assert_eq!((reported, spent), (0, 0));
            if outcome != PrimeSlice::Pending {
                assert_eq!(outcome, PrimeSlice::Declined);
                break;
            }
        }
        let session = bytes_session(&bytes);
        let doc = session.engine.doc();
        prime_to_stories(doc, 4096, 512);
        let (outcome, reported, _) = charged_slice(doc, u32::MAX, u32::MAX, 4096, 512);
        assert_eq!(outcome, PrimeSlice::Pending);
        assert!(reported > 0);
        edit_body(&session);
        let declined = charged_slice(doc, u32::MAX, u32::MAX, 4096, 512);
        assert_eq!(declined, (PrimeSlice::Declined, 0, 0));
    }

    #[test]
    fn priming_any_number_of_segments_at_a_time_matches_one_shot() {
        let bytes = multi_chunk_docx();
        let whole = bytes_session(&bytes);
        assert!(whole.prime_save_seed_states(u32::MAX, u32::MAX));
        let whole_source = whole.engine.doc().source_index().unwrap();
        let whole_plan = whole.paragraph_save_plan().unwrap();
        for segments_per_slice in [1, 2, 3, 5, 7, 512] {
            for max_bytes in [1, 4096, u32::MAX] {
                let label = format!("{segments_per_slice} segments, {max_bytes} bytes");
                let sliced = bytes_session(&bytes);
                let doc = sliced.engine.doc();
                let (outcome, slices) =
                    prime_in_slices(doc, u32::MAX, max_bytes, segments_per_slice);
                assert_eq!(outcome, PrimeSlice::Known, "{label}");
                assert_eq!(slices == 0, max_bytes == u32::MAX, "{label}");
                assert!(doc.prime_progress.lock().unwrap().is_none(), "{label}");
                let source = doc.source_index().unwrap();
                assert_eq!(source.reseed_calls.load(Ordering::Relaxed), 0, "{label}");
                assert_same_seed_states(&source, &whole_source);
                assert_eq!(sliced.paragraph_save_plan().unwrap(), whole_plan, "{label}");
            }
        }
    }

    #[test]
    fn comment_anchors_decoded_once_resolve_as_each_story_does() {
        let session = bytes_session(&multi_chunk_docx());
        let doc = session.engine.doc();
        let txn = doc.yrs_doc().transact();
        let grouped = crate::canonical::comment_anchors_by_story(&txn);
        let scan = doc.committed_scan(&txn);
        let mut anchored = 0;
        for story in &scan.stories {
            let resolved = grouped
                .get(story)
                .map(|anchors| crate::canonical::resolve_comment_anchors(&txn, anchors))
                .unwrap_or_default();
            let expected = crate::canonical::story_comment_anchors(&txn, story);
            assert_eq!(resolved, expected, "{story}");
            anchored += usize::from(!resolved.is_empty());
        }
        assert!(anchored >= 2, "{anchored}");
    }

    #[test]
    fn sliced_priming_declines_past_the_inflated_budget_a_segment_at_a_time() {
        let session = save_seed_session();
        let doc = session.engine.doc();
        let source = doc.source_index().unwrap();
        let packed = source.bytes().as_ref().len() as u32;
        let package = ooxml_opc::RetainedPackage::from_bytes(source.bytes()).unwrap();
        let inflated = package.parts().map(|(_, size)| size).sum::<u64>() as u32;
        let size = packed.max(inflated);
        assert!(size > 0);
        assert_eq!(prime_in_slices(doc, size - 1, 1, 1).0, PrimeSlice::Declined);
        assert!(doc.prime_progress.lock().unwrap().is_none());
        assert!(!source.seed_states_initialized());
        let (outcome, slices) = prime_in_slices(doc, size, 1, 1);
        assert_eq!(outcome, PrimeSlice::Known);
        assert!(slices > 3, "{slices}");
        assert!(source.seed_states_initialized());
        assert_eq!(source.reseed_calls.load(Ordering::Relaxed), 0);
    }

    #[test]
    fn a_commit_at_any_prime_slice_position_declines() {
        use crate::seed::fixture;
        let table = format!(
            r#"<w:tbl><w:tblPr><w:tblW w:w="0" w:type="auto"/></w:tblPr><w:tblGrid><w:gridCol w:w="2000"/></w:tblGrid><w:tr><w:tc><w:tcPr/>{}</w:tc></w:tr></w:tbl>"#,
            fixture::para("20000001", &commented(2, "Cell")),
        );
        let bytes = commented_docx(
            &format!(
                "{}{table}{}",
                fixture::para("10000001", &commented(1, "Body")),
                fixture::para("10000002", &fixture::run("After"))
            ),
            2,
        );
        for segments_per_slice in [1, 512] {
            let undisturbed = bytes_session(&bytes);
            let (outcome, slices) =
                prime_in_slices(undisturbed.engine.doc(), u32::MAX, 1, segments_per_slice);
            assert_eq!(outcome, PrimeSlice::Known);
            assert!(slices > 3, "{slices}");
            let mut phases = Vec::new();
            for committed_after in 1..=slices {
                let session = bytes_session(&bytes);
                let expected = bytes_session(&bytes);
                let doc = session.engine.doc();
                for _ in 0..committed_after {
                    assert_eq!(
                        doc.prime_save_seed_states_slice_with(
                            u32::MAX,
                            u32::MAX,
                            1,
                            segments_per_slice,
                        ),
                        PrimeSlice::Pending
                    );
                }
                phases.push(
                    doc.prime_progress
                        .lock()
                        .unwrap()
                        .as_ref()
                        .map(|progress| progress.phase),
                );
                for session in [&session, &expected] {
                    session
                        .engine
                        .doc()
                        .insert_text(
                            &ctx(),
                            Position::new("body", 0),
                            "New ",
                            FormatPolicy::Plain,
                        )
                        .unwrap();
                }
                assert_eq!(
                    doc.prime_save_seed_states_slice_with(
                        u32::MAX,
                        u32::MAX,
                        1,
                        segments_per_slice,
                    ),
                    PrimeSlice::Declined,
                    "{segments_per_slice}: {committed_after}"
                );
                assert!(doc.prime_progress.lock().unwrap().is_none());
                let source = doc.source_index().unwrap();
                assert!(!source.seed_states_initialized());
                assert_eq!(source.reseed_calls.load(Ordering::Relaxed), 0);
                assert_eq!(
                    session.paragraph_save_plan().unwrap(),
                    expected.paragraph_save_plan().unwrap()
                );
                assert_eq!(source.reseed_calls.load(Ordering::Relaxed), 1);
            }
            phases.dedup();
            assert_eq!(
                phases[..3],
                [
                    Some(PrimePhase::Scan),
                    Some(PrimePhase::Anchors),
                    Some(PrimePhase::Stories)
                ]
            );
        }
    }

    #[test]
    fn a_map_collected_behind_the_observer_declines_the_prime() {
        let session = bytes_session(&multi_chunk_docx());
        let doc = session.engine.doc();
        let mut held = false;
        for _ in 0..12_000 {
            assert_eq!(
                doc.prime_save_seed_states_slice_with(u32::MAX, u32::MAX, 1, 1),
                PrimeSlice::Pending
            );
            held = doc
                .prime_progress
                .lock()
                .unwrap()
                .as_ref()
                .and_then(|progress| progress.current.as_ref())
                .is_some_and(|(story, fingerprint)| {
                    story == "body" && fingerprint.cursor.len() > 100
                });
            if held {
                break;
            }
        }
        assert!(held);
        let epoch = doc.committed_epoch();
        {
            let mut txn = doc.yrs_doc().transact_mut();
            txn.commit();
            let body = crate::story_text(&txn, "body").unwrap();
            let len = body.len(&txn);
            body.remove_range(&mut txn, len - 5, 5);
            txn.gc(None);
        }
        assert_eq!(doc.committed_epoch(), epoch);
        assert_eq!(prime_in_slices(doc, u32::MAX, 1, 1).0, PrimeSlice::Declined);
        assert!(doc.prime_progress.lock().unwrap().is_none());
        let source = doc.source_index().unwrap();
        assert!(!source.seed_states_initialized());
    }

    fn prime_phase(doc: &EditingDoc) -> Option<PrimePhase> {
        doc.prime_progress
            .lock()
            .unwrap()
            .as_ref()
            .map(|progress| progress.phase)
    }

    fn cached_scan(doc: &EditingDoc) -> Option<(u64, Arc<Scan>)> {
        doc.scan_cache.0.lock().unwrap().clone()
    }

    fn same_cache(left: &Option<(u64, Arc<Scan>)>, right: &Option<(u64, Arc<Scan>)>) -> bool {
        match (left, right) {
            (None, None) => true,
            (Some((left_epoch, left)), Some((right_epoch, right))) => {
                left_epoch == right_epoch && Arc::ptr_eq(left, right)
            }
            _ => false,
        }
    }

    fn prime_slice(doc: &EditingDoc, segments_per_slice: usize) -> PrimeSlice {
        doc.prime_save_seed_states_slice_with(u32::MAX, u32::MAX, 1, segments_per_slice)
    }

    fn edit_body(session: &crate::session::EditSessionCore) {
        session
            .engine
            .doc()
            .insert_text(
                &ctx(),
                Position::new("body", 0),
                "New ",
                FormatPolicy::Plain,
            )
            .unwrap();
    }

    /// Each pending slice's phase in an undisturbed prime, and how many end in the scan.
    fn prime_phases(bytes: &[u8], segments_per_slice: usize) -> (Vec<Option<PrimePhase>>, usize) {
        let session = bytes_session(bytes);
        let doc = session.engine.doc();
        let mut phases = Vec::new();
        loop {
            match prime_slice(doc, segments_per_slice) {
                PrimeSlice::Pending => phases.push(prime_phase(doc)),
                outcome => {
                    assert_eq!(outcome, PrimeSlice::Known, "{segments_per_slice}");
                    break;
                }
            }
        }
        let scanning = phases
            .iter()
            .take_while(|phase| **phase == Some(PrimePhase::Scan))
            .count();
        (phases, scanning)
    }

    #[test]
    fn a_scan_primed_in_slices_equals_a_whole_scan() {
        let bytes = multi_chunk_docx();
        for segments_per_slice in [1, 2, 7, 1 << 20] {
            let session = bytes_session(&bytes);
            let doc = session.engine.doc();
            *doc.scan_cache.0.lock().unwrap() = None;
            let epoch = doc.committed_epoch();
            assert_eq!(prime_slice(doc, segments_per_slice), PrimeSlice::Pending);
            let mut scan_slices = 0;
            while prime_phase(doc) == Some(PrimePhase::Scan) {
                assert!(cached_scan(doc).is_none(), "{segments_per_slice}");
                assert_eq!(prime_slice(doc, segments_per_slice), PrimeSlice::Pending);
                scan_slices += 1;
            }
            assert_eq!(prime_phase(doc), Some(PrimePhase::Anchors));
            assert_eq!(
                scan_slices > 1,
                segments_per_slice < 1 << 20,
                "{segments_per_slice}"
            );
            let (cached_epoch, cached) = cached_scan(doc).unwrap();
            assert_eq!(cached_epoch, epoch);
            let txn = doc.yrs_doc().transact();
            let whole = Scan::new(&txn);
            assert_eq!(
                scan_view(&cached),
                scan_view(&whole),
                "{segments_per_slice}"
            );
            assert!(whole.pilcrows.len() > 1500 && !whole.parents.is_empty());
            drop(txn);
            assert_eq!(
                prime_in_slices(doc, u32::MAX, 1, segments_per_slice).0,
                PrimeSlice::Known
            );
        }
    }

    #[test]
    fn an_edit_after_any_prime_slice_leaves_no_partial_scan() {
        let bytes = multi_chunk_docx();
        for segments_per_slice in [1, 7, 512] {
            let (phases, scanning) = prime_phases(&bytes, segments_per_slice);
            let positions: BTreeSet<usize> = [
                1,
                2,
                scanning / 2,
                scanning,
                scanning + 1,
                scanning + 2,
                phases.len() / 2,
                phases.len(),
            ]
            .into_iter()
            .filter(|after| (1..=phases.len()).contains(after))
            .collect();
            for committed_after in positions {
                let label = format!("{segments_per_slice}: {committed_after}");
                let session = bytes_session(&bytes);
                let doc = session.engine.doc();
                *doc.scan_cache.0.lock().unwrap() = None;
                for _ in 0..committed_after {
                    assert_eq!(
                        prime_slice(doc, segments_per_slice),
                        PrimeSlice::Pending,
                        "{label}"
                    );
                }
                let phase = prime_phase(doc);
                assert_eq!(phase, phases[committed_after - 1], "{label}");
                if phase == Some(PrimePhase::Scan) {
                    assert!(cached_scan(doc).is_none(), "{label}");
                }
                edit_body(&session);
                let before = cached_scan(doc);
                assert_eq!(
                    prime_slice(doc, segments_per_slice),
                    PrimeSlice::Declined,
                    "{label}"
                );
                assert!(doc.prime_progress.lock().unwrap().is_none(), "{label}");
                assert!(same_cache(&cached_scan(doc), &before), "{label}");
                let source = doc.source_index().unwrap();
                assert!(!source.seed_states_initialized(), "{label}");
            }
        }
    }

    #[test]
    fn a_declined_sliced_scan_leaves_the_save_scan_of_an_unprimed_session() {
        let bytes = multi_chunk_docx();
        for segments_per_slice in [1, 7] {
            let (_, scanning) = prime_phases(&bytes, segments_per_slice);
            let positions: BTreeSet<usize> = [1, 2, scanning / 2, scanning, scanning + 1]
                .into_iter()
                .filter(|after| *after >= 1)
                .collect();
            for committed_after in positions {
                let label = format!("{segments_per_slice}: {committed_after}");
                let primed = bytes_session(&bytes);
                let unprimed = bytes_session(&bytes);
                let doc = primed.engine.doc();
                for _ in 0..committed_after {
                    assert_eq!(
                        prime_slice(doc, segments_per_slice),
                        PrimeSlice::Pending,
                        "{label}"
                    );
                }
                edit_body(&primed);
                edit_body(&unprimed);
                assert_eq!(
                    prime_slice(doc, segments_per_slice),
                    PrimeSlice::Declined,
                    "{label}"
                );
                assert_eq!(
                    scan_view(&checked_scan(doc)),
                    scan_view(&checked_scan(unprimed.engine.doc())),
                    "{label}"
                );
                assert_eq!(
                    primed.paragraph_save_plan().unwrap(),
                    unprimed.paragraph_save_plan().unwrap(),
                    "{label}"
                );
            }
        }
    }

    #[test]
    fn priming_with_a_sliced_scan_records_the_one_shot_seed_states() {
        let opens: [fn() -> crate::session::EditSessionCore; 2] =
            [principal_session, || bytes_session(&multi_chunk_docx())];
        for open in opens {
            let whole = open();
            assert!(whole.prime_save_seed_states(u32::MAX, u32::MAX));
            let whole_source = whole.engine.doc().source_index().unwrap();
            let whole_plan = whole.paragraph_save_plan().unwrap();
            for segments_per_slice in [1, 2, 7, 1 << 20] {
                for max_bytes in [1, u32::MAX - 1] {
                    let label = format!("{segments_per_slice} segments, {max_bytes} bytes");
                    let sliced = open();
                    let doc = sliced.engine.doc();
                    *doc.scan_cache.0.lock().unwrap() = None;
                    let slice = || {
                        doc.prime_save_seed_states_slice_with(
                            u32::MAX,
                            u32::MAX,
                            max_bytes,
                            segments_per_slice,
                        )
                    };
                    assert_eq!(slice(), PrimeSlice::Pending, "{label}");
                    let mut scan_slices = 0;
                    while prime_phase(doc) == Some(PrimePhase::Scan) {
                        assert_eq!(slice(), PrimeSlice::Pending, "{label}");
                        scan_slices += 1;
                    }
                    assert_eq!(scan_slices > 1, segments_per_slice < 1 << 20, "{label}");
                    let (outcome, _) =
                        prime_in_slices(doc, u32::MAX, max_bytes, segments_per_slice);
                    assert_eq!(outcome, PrimeSlice::Known, "{label}");
                    assert!(doc.prime_progress.lock().unwrap().is_none(), "{label}");
                    let source = doc.source_index().unwrap();
                    assert_eq!(source.reseed_calls.load(Ordering::Relaxed), 0, "{label}");
                    assert_same_seed_states(&source, &whole_source);
                    let (epoch, cached) = cached_scan(doc).unwrap();
                    assert_eq!(epoch, doc.committed_epoch(), "{label}");
                    let txn = doc.yrs_doc().transact();
                    assert_eq!(scan_view(&cached), scan_view(&Scan::new(&txn)), "{label}");
                    drop(txn);
                    assert_eq!(sliced.paragraph_save_plan().unwrap(), whole_plan, "{label}");
                }
            }
            let reused = open();
            let doc = reused.engine.doc();
            let txn = doc.yrs_doc().transact();
            let scan = doc.committed_scan(&txn);
            drop(txn);
            let before = cached_scan(doc);
            assert_eq!(prime_slice(doc, 1), PrimeSlice::Pending);
            assert_eq!(prime_phase(doc), Some(PrimePhase::Scan));
            assert_eq!(prime_slice(doc, 1), PrimeSlice::Pending);
            assert_eq!(prime_phase(doc), Some(PrimePhase::Anchors));
            assert_eq!(prime_in_slices(doc, u32::MAX, 1, 1).0, PrimeSlice::Known);
            assert!(same_cache(&cached_scan(doc), &before));
            assert!(Arc::ptr_eq(&cached_scan(doc).unwrap().1, &scan));
            let source = doc.source_index().unwrap();
            assert_eq!(source.reseed_calls.load(Ordering::Relaxed), 0);
            assert_same_seed_states(&source, &whole_source);
            assert_eq!(reused.paragraph_save_plan().unwrap(), whole_plan);
        }
    }

    #[test]
    fn promoted_block_paragraphs_after_plain_and_offset_tables_splice_at_the_block_edge() {
        let xml = concat!(
            "<w:document xmlns:w=\"http://schemas.openxmlformats.org/wordprocessingml/2006/main\">",
            "<w:body><w:p><w:r><w:t>Title</w:t></w:r></w:p><w:tbl><w:tblGrid>",
            "<w:gridCol w:w=\"10\"/><w:gridCol w:w=\"10\"/><w:gridCol w:w=\"10\"/>",
            "</w:tblGrid><w:tr><w:trPr><w:gridAfter w:val=\"1\"/></w:trPr>",
            "<w:tc><w:tcPr><w:gridSpan w:val=\"2\"/></w:tcPr>",
            "<w:p><w:r><w:t>Cell</w:t></w:r></w:p></w:tc></w:tr><w:tr>",
            "<w:tc><w:tcPr><w:gridSpan w:val=\"3\"/></w:tcPr>",
            "<w:p><w:r><w:t>Last</w:t></w:r></w:p></w:tc></w:tr></w:tbl>",
            "</w:body></w:document>",
        );
        for shaped in [false, true] {
            let xml = if shaped {
                xml.to_owned()
            } else {
                xml.replace(
                    "<w:gridCol w:w=\"10\"/><w:gridCol w:w=\"10\"/><w:gridCol w:w=\"10\"/>",
                    "<w:gridCol w:w=\"10\"/>",
                )
                .replace("<w:trPr><w:gridAfter w:val=\"1\"/></w:trPr>", "")
                .replace("<w:gridSpan w:val=\"2\"/>", "")
                .replace("<w:gridSpan w:val=\"3\"/>", "")
            };
            let parts = [
                (
                    "[Content_Types].xml".to_owned(),
                    br#"<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/><Override PartName="/word/document.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"/></Types>"#.to_vec(),
                ),
                (
                    "_rels/.rels".to_owned(),
                    br#"<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="doc" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="word/document.xml"/></Relationships>"#.to_vec(),
                ),
                ("word/document.xml".to_owned(), xml.as_bytes().to_vec()),
            ];
            let bytes = ooxml_opc::rezip_parts(&parts).unwrap();
            let doc = EditingDoc::new(41);
            crate::seed_from_docx(&doc, &bytes).unwrap();
            let target = doc.paragraphs("body").unwrap()[1].para_id.clone();
            assert!(
                doc.paragraph_identities()
                    .paragraphs
                    .iter()
                    .any(|identity| {
                        matches!(
                            &identity.paragraph,
                            ParagraphRef::Session { para_id, .. } if para_id == &target
                        ) && identity.origin == ParagraphOrigin::Synthetic
                    })
            );
            doc.apply_edits(
                &EditRequest {
                    expect_version: doc.version(),
                    source: EditSource::Host,
                    history: EditHistory::Separate,
                    steps: vec![EditStep::new(EditOperation::InsertParagraphs {
                        target: ParagraphTarget {
                            story: "body".to_owned(),
                            para_id: target.clone(),
                        },
                        at: TargetEdge::End,
                        paragraphs: vec![ParagraphInput {
                            runs: None,
                            text: "Inserted".to_owned(),
                            style_id: None,
                        }],
                    })],
                },
                &UndoSession::new(),
            )
            .unwrap()
            .unwrap();
            let identities = doc.paragraph_identities();
            let anchor = identities
                .paragraphs
                .iter()
                .find(|identity| {
                    matches!(
                        &identity.paragraph,
                        ParagraphRef::Session { para_id, .. } if para_id == &target
                    )
                })
                .unwrap();
            assert_eq!(anchor.origin, ParagraphOrigin::Authored);
            assert!(anchor.ooxml_para_id.is_some());
            assert_eq!(
                identities
                    .paragraphs
                    .iter()
                    .filter(|identity| identity.origin == ParagraphOrigin::Authored)
                    .count(),
                2
            );
            let part = doc
                .paragraph_save_plan()
                .spliced_parts
                .into_iter()
                .find(|part| part.part == "word/document.xml")
                .unwrap();
            assert_eq!(part.inserted, vec![SpliceAnchor::After(2); 2]);
            assert!(part.changed.is_empty());
            assert!(part.table_patches.is_empty());
            assert!(part.removed.is_empty());
            assert_eq!(part.paragraphs.len(), 3);
            let at = doc.paragraph_mark_position(&target).unwrap();
            doc.insert_text(&ctx(), at, "Block note", FormatPolicy::Plain)
                .unwrap();
            let part = doc
                .paragraph_save_plan()
                .spliced_parts
                .into_iter()
                .find(|part| part.part == "word/document.xml")
                .unwrap();
            assert_eq!(part.inserted, vec![SpliceAnchor::After(2); 2]);
            assert!(part.changed.is_empty());
            assert!(part.table_patches.is_empty());
        }
    }

    #[test]
    fn paragraph_records_still_promote_an_empty_synthetic_paragraph_at_either_boundary() {
        for at in [0, 1] {
            let doc = EditingDoc::new(41);
            doc.create_story("body", "", "Normal", "left").unwrap();
            let target = {
                let mut txn = doc.yrs_doc().transact_mut();
                let story = story_ref(&txn, "body").unwrap();
                let (_, map) = crate::next_pilcrow(&story, &txn, 0).unwrap();
                map.insert(&mut txn, PARA_ORIGIN, SYNTHETIC);
                map_string(&map, &txn, PARA_ID).unwrap()
            };
            doc.insert_paragraph_records(
                "body",
                at,
                &[crate::ops::paragraph::ParagraphRecord {
                    text: "Inserted".to_owned(),
                    runs: Vec::new(),
                    properties: Vec::new(),
                    run: Vec::new(),
                }],
            )
            .unwrap();
            let identities = doc.paragraph_identities();
            let anchor = identities
                .paragraphs
                .iter()
                .find(|identity| {
                    matches!(
                        &identity.paragraph,
                        ParagraphRef::Session { para_id, .. } if para_id == &target
                    )
                })
                .unwrap();
            assert_eq!(anchor.origin, ParagraphOrigin::Authored);
            assert!(anchor.ooxml_para_id.is_some());
        }
    }

    #[test]
    fn candidate_unit_digest_matches_save_with_comment_boundaries() {
        let doc = EditingDoc::new(77114);
        doc.create_story("body", "A😀B", "Normal", "left").unwrap();
        doc.split_paragraph(&ctx(), Position::new("body", 3), None)
            .unwrap();
        let comments = BTreeMap::from([
            ("alpha".to_owned(), vec![(0, 2), (3, 3)]),
            ("beta".to_owned(), vec![(4, 5)]),
        ]);
        let (_, units) = story_fingerprint(&doc, "body", &comments).unwrap();
        assert_eq!(units.len(), 2);
        for mut unit in units {
            let segments = unit.segments.take().unwrap();
            assert_eq!(
                run_size_fingerprint(
                    segments.into_iter(),
                    unit.markers
                        .iter()
                        .map(|(at, key, end)| (*at, key.as_str(), *end)),
                ),
                Some(unit.digest),
            );
        }
    }

    #[test]
    fn segment_text_len_counts_a_shared_string_at_every_use() {
        let url: Arc<str> = Arc::from("data:image/png;base64,AQID");
        let source = HashMap::from([("src".to_owned(), Any::String(Arc::clone(&url)))]);
        let item = Any::Map(Arc::new(source));
        let payload = BTreeMap::from([("content".to_owned(), Any::Array(vec![item; 3].into()))]);
        let segment = crate::StorySegment {
            content: crate::SegmentContent::OtherEmbed {
                kind: "sdt".to_owned(),
                payload,
            },
            attributes: BTreeMap::new(),
        };
        assert!(segment_text_len(&segment) >= 3 * url.len());
    }

    #[test]
    fn segment_canonical_writes_the_bytes_of_its_sorted_value() {
        let map = |entries: Vec<(&str, Any)>| {
            entries
                .into_iter()
                .map(|(key, value)| (key.to_owned(), value))
                .collect::<HashMap<_, _>>()
        };
        let tree = |entries: Vec<(&str, Any)>| {
            entries
                .into_iter()
                .map(|(key, value)| (key.to_owned(), value))
                .collect::<BTreeMap<_, _>>()
        };
        let nested = Any::Map(Arc::new(map(vec![
            ("zeta", Any::Number(1.0)),
            ("alpha", Any::Number(1.5)),
            ("Beta", Any::Number(-0.0)),
            ("nan", Any::Number(f64::NAN)),
            ("inf", Any::Number(f64::NEG_INFINITY)),
            ("huge", Any::Number(1e300)),
            ("tiny", Any::Number(5e-324)),
            ("big", Any::BigInt(i64::MIN)),
            ("yes", Any::Bool(true)),
            ("none", Any::Null),
            ("gone", Any::Undefined),
            ("bytes", Any::Buffer(Arc::from(&[0u8, 7, 255][..]))),
            (
                "é\"\\/\n\u{1}",
                Any::String(Arc::from("quote \" slash \\ / tab \t ctrl \u{1f} 😀")),
            ),
            (
                "list",
                Any::Array(Arc::from(vec![
                    Any::Map(Arc::new(map(vec![
                        ("b", Any::Null),
                        ("a", Any::Number(2.0)),
                    ]))),
                    Any::Array(Arc::from(Vec::<Any>::new())),
                    Any::String(Arc::from("")),
                ])),
            ),
            ("empty", Any::Map(Arc::new(HashMap::new()))),
        ])));
        let attributes = [
            BTreeMap::new(),
            tree(vec![("bold", Any::Bool(true)), ("style", nested.clone())]),
        ];
        let pilcrows = [
            tree(vec![]),
            tree(vec![
                ("styleId", Any::String(Arc::from("Heading1"))),
                ("deep", nested.clone()),
            ]),
            tree(vec![
                ("sectPr", nested.clone()),
                ("_sectionProperties", Any::Null),
                ("sectionBreakType", Any::String(Arc::from("nextPage"))),
                ("align", Any::String(Arc::from("center"))),
            ]),
            tree(vec![("sectPr", Any::Null)]),
        ];
        let mut contents = vec![
            crate::SegmentContent::Text(String::new()),
            crate::SegmentContent::Text("plain é 😀 \"q\" \\ \u{0} \u{7f} \u{2028}".to_owned()),
            crate::SegmentContent::OtherEmbed {
                kind: "table".to_owned(),
                payload: BTreeMap::new(),
            },
            crate::SegmentContent::OtherEmbed {
                kind: "image \"x\"".to_owned(),
                payload: tree(vec![
                    ("src", Any::String(Arc::from("data:image/png;base64,AQID"))),
                    ("nested", nested.clone()),
                ]),
            },
        ];
        contents.extend(pilcrows.into_iter().map(|values| {
            crate::SegmentContent::Pilcrow(crate::ParagraphProperties {
                para_id: "1A2B3C4D".to_owned(),
                values,
            })
        }));
        let (mut entry, mut section) = (Vec::new(), Vec::new());
        for content in contents {
            for attributes in &attributes {
                let segment = crate::StorySegment {
                    content: content.clone(),
                    attributes: attributes.clone(),
                };
                let value = segment_value(&segment);
                let mut section_value = value.clone();
                if let Some(properties) = section_value[0]["pilcrow"].as_object_mut() {
                    properties.remove("sectPr");
                    properties.remove("_sectionProperties");
                    properties.remove("sectionBreakType");
                }
                segment_canonical(&segment, &mut entry, &mut section);
                assert_eq!(
                    String::from_utf8(entry.clone()).unwrap(),
                    String::from_utf8(serde_json::to_vec(&value).unwrap()).unwrap()
                );
                assert_eq!(
                    String::from_utf8(section.clone()).unwrap(),
                    String::from_utf8(serde_json::to_vec(&section_value).unwrap()).unwrap()
                );
            }
        }
    }

    #[test]
    fn a_long_segment_is_told_apart_by_the_same_digests_as_a_short_one() {
        let digested = |content: crate::SegmentContent| {
            let (mut entry, mut section) = (Vec::new(), Vec::new());
            let attributes = BTreeMap::new();
            let segment = crate::StorySegment {
                content,
                attributes,
            };
            let length = segment_digested(&segment, &mut entry, &mut section);
            assert_eq!(
                length,
                serde_json::to_vec(&segment_value(&segment)).unwrap().len()
            );
            assert!(entry.len() <= LONG_SEGMENT && section.len() <= LONG_SEGMENT + 15);
            (entry, section)
        };
        for size in [1, LONG_SEGMENT - 40, LONG_SEGMENT, 5 * LONG_SEGMENT] {
            let filler = "x".repeat(size);
            let text = |end: &str| digested(crate::SegmentContent::Text(format!("{filler}{end}")));
            assert_eq!(text("a"), text("a"));
            assert!(text("a").0 != text("b").0 && text("a").1 != text("b").1);
            let mark = |align: &str, section: Option<&str>| {
                let mut values = BTreeMap::from([
                    ("filler".to_owned(), Any::String(Arc::from(filler.as_str()))),
                    ("align".to_owned(), Any::String(Arc::from(align))),
                ]);
                if let Some(section) = section {
                    values.insert("sectPr".to_owned(), Any::String(Arc::from(section)));
                }
                digested(crate::SegmentContent::Pilcrow(crate::ParagraphProperties {
                    para_id: "1A2B3C4D".to_owned(),
                    values,
                }))
            };
            let long = "s".repeat(LONG_SEGMENT);
            let plain = mark("left", None);
            for section in ["next", long.as_str()] {
                let broken = mark("left", Some(section));
                assert!(broken.0 != plain.0 && broken.1 == plain.1, "{size}");
                assert!(mark("right", Some(section)).1 != plain.1, "{size}");
            }
        }
    }

    #[test]
    fn media_sources_have_the_same_fingerprint_in_both_seed_modes() {
        let bytes =
            ooxml_opc::rezip_parts(&[("word/media/picture.png".to_owned(), vec![1, 2, 3, 4])])
                .unwrap();
        let table = docx_parse::media::MediaTable::new(
            ooxml_opc::RetainedPackage::new(Arc::from(bytes)).unwrap(),
        )
        .unwrap();
        let url = table.data_url(0).unwrap();
        for key in [
            "src",
            "shapeJson",
            "chartJson",
            "fieldData",
            "propertiesJson",
        ] {
            let document = |src: &str| {
                let doc = EditingDoc::new(7);
                doc.create_story("body", "", "Normal", "left").unwrap();
                let value = if key == "src" {
                    src.to_owned()
                } else {
                    serde_json::json!({"nested": [{"src": src, "label": "media:0"}]}).to_string()
                };
                doc.apply_raw_ops(
                    "body",
                    vec![crate::RawOp::InsertEmbed {
                        index: 0,
                        kind: "image".into(),
                        payload: vec![(key.into(), Any::String(value.into()))],
                        attrs: Default::default(),
                    }],
                    &ctx(),
                )
                .unwrap();
                doc
            };
            let default = document(&url);
            let expected = story_fingerprint(&default, "body", &BTreeMap::new()).unwrap();
            let segments = default.story_segments("body").unwrap();
            default.install_media(table.clone());
            assert_eq!(
                story_fingerprint(&default, "body", &BTreeMap::new()),
                Some(expected.clone()),
                "{key}"
            );
            let mut normalized = segments.clone();
            crate::media::write_segment_data_urls(&mut normalized, &table).unwrap();
            assert_eq!(normalized, segments, "{key}");
            let tokens = document("media:0");
            tokens.install_media(table.clone());
            assert_eq!(
                story_fingerprint(&tokens, "body", &BTreeMap::new()),
                Some(expected.clone()),
                "{key}"
            );
            let changed = document("data:image/png;base64,AQIDBQ==");
            changed.install_media(table.clone());
            assert_ne!(
                story_fingerprint(&changed, "body", &BTreeMap::new()),
                Some(expected),
                "{key}"
            );
        }
    }

    #[test]
    fn a_removed_display_only_key_stays_removed_when_its_value_nests_one() {
        let map = |entries: Vec<(&str, Any)>| {
            Any::Map(Arc::new(
                entries
                    .into_iter()
                    .map(|(key, value)| (key.to_owned(), value))
                    .collect(),
            ))
        };
        let nested = map(vec![
            ("kind", Any::String("image".into())),
            ("payload", map(vec![("horizontalRule", Any::Bool(true))])),
        ]);
        let picture = map(vec![
            ("src", Any::String("media:0".into())),
            ("horizontalRule", nested),
        ]);
        let Some(Any::Map(stripped)) = without_display_only_keys(Some("image"), &picture) else {
            panic!("the rule key is stripped");
        };
        assert!(!stripped.contains_key("horizontalRule"));
        assert!(stripped.contains_key("src"));
    }

    #[test]
    fn display_only_keys_leave_the_fingerprint_unchanged() {
        let fingerprint = |kind: &str, payload: Vec<(String, Any)>| {
            let doc = EditingDoc::new(7);
            doc.create_story("body", "", "Normal", "left").unwrap();
            doc.apply_raw_ops(
                "body",
                vec![crate::RawOp::InsertEmbed {
                    index: 0,
                    kind: kind.into(),
                    payload,
                    attrs: Default::default(),
                }],
                &ctx(),
            )
            .unwrap();
            story_fingerprint(&doc, "body", &BTreeMap::new()).unwrap()
        };
        let picture = |rule: bool| {
            let mut payload = vec![("src".to_owned(), Any::String("media:0".into()))];
            if rule {
                payload.push(("horizontalRule".to_owned(), Any::Bool(true)));
            }
            payload
        };
        let content_control = |kind: &str, rule: bool| {
            let item = HashMap::from([
                ("kind".to_owned(), Any::String(kind.into())),
                (
                    "payload".to_owned(),
                    Any::Map(Arc::new(picture(rule).into_iter().collect())),
                ),
            ]);
            vec![(
                "content".to_owned(),
                Any::Array(Arc::from(vec![Any::Map(Arc::new(item))])),
            )]
        };
        assert_eq!(
            fingerprint("image", picture(true)),
            fingerprint("image", picture(false))
        );
        assert_eq!(
            fingerprint("sdt", content_control("image", true)),
            fingerprint("sdt", content_control("image", false))
        );
        assert_ne!(
            fingerprint("shape", picture(true)),
            fingerprint("shape", picture(false))
        );
        assert_ne!(
            fingerprint("sdt", content_control("shape", true)),
            fingerprint("sdt", content_control("shape", false))
        );
    }

    fn session(story: &str, key: &str) -> ParagraphRef {
        ParagraphRef::Session {
            story: story.into(),
            para_id: key.into(),
        }
    }

    fn ids(doc: &EditingDoc) -> Vec<(ParagraphRef, Option<String>)> {
        doc.paragraph_identities()
            .paragraphs
            .into_iter()
            .map(|identity| (identity.paragraph, identity.ooxml_para_id))
            .collect()
    }

    /// Binds `id` to the paragraph `key` as its own claim, as an allocation would.
    fn claim_id(doc: &EditingDoc, key: &str, id: &str, published: bool) {
        let mut txn = doc.transact_for(&EditCtx::system(""));
        let pilcrow = Scan::new(&txn)
            .pilcrows
            .into_iter()
            .find(|pilcrow| pilcrow.key == key)
            .unwrap();
        record_claim(&mut txn, id, key, ParagraphIdOrigin::Authored, published);
        pilcrow.map.insert(&mut txn, OOXML_PARA_ID, id);
    }

    #[test]
    fn a_split_keeps_the_first_half_id_and_allocates_the_second_half_one() {
        let doc = EditingDoc::new(7);
        let first = doc.create_story("body", "abcd", "Normal", "left").unwrap();
        assert_eq!(doc.paragraph_identities().paragraphs[0].ooxml_para_id, None);
        let first_id = doc.persist_paragraph_ids().unwrap().assignments[0]
            .ooxml_para_id
            .clone();
        let split = doc
            .split_paragraph(&ctx(), Position::new("body", 2), None)
            .unwrap();
        let identities = doc.paragraph_identities().paragraphs;
        assert_eq!(identities[0].paragraph, session("body", &first));
        assert_eq!(
            identities[0].ooxml_para_id.as_deref(),
            Some(first_id.as_str())
        );
        assert_eq!(identities[0].id_origin, Some(ParagraphIdOrigin::Persisted));
        let second = identities[1].ooxml_para_id.clone().unwrap();
        assert_ne!(second, first_id);
        assert_eq!(identities[1].id_origin, Some(ParagraphIdOrigin::Authored));
        assert_eq!(identities[1].origin, ParagraphOrigin::Authored);
        assert_eq!(
            second,
            format_paragraph_id(docx_parse::paragraph_identity::paragraph_id_candidate(
                &split.second_para_id,
                0
            ))
        );
    }

    #[test]
    fn deleted_identities_stay_reserved_and_undo_restores_them() {
        let doc = EditingDoc::new(7);
        doc.create_story("body", "abcd", "Normal", "left").unwrap();
        let mut undo = doc.undo_manager();
        let split = doc
            .split_paragraph(&ctx(), Position::new("body", 2), None)
            .unwrap();
        let second = doc.paragraph_identities().paragraphs[1]
            .ooxml_para_id
            .clone()
            .unwrap();
        assert!(undo.undo());
        assert_eq!(doc.paragraph_identities().paragraphs.len(), 1);
        let txn = doc.yrs_doc().transact();
        assert!(
            Seen::scan(&txn)
                .ids
                .contains(&parse_paragraph_id(&second).unwrap())
        );
        drop(txn);
        assert!(undo.redo());
        let restored = &doc.paragraph_identities().paragraphs[1];
        assert_eq!(restored.paragraph, session("body", &split.second_para_id));
        assert_eq!(restored.ooxml_para_id.as_deref(), Some(second.as_str()));
    }

    fn scan_view(scan: &Scan) -> (Vec<String>, Vec<String>, BTreeMap<String, String>) {
        let pilcrows = scan.pilcrows.iter().map(|pilcrow| {
            format!(
                "{} {} {:?} {:?} {} {} {:?}",
                pilcrow.story,
                pilcrow.key,
                pilcrow.allocated,
                pilcrow.source,
                pilcrow.synthetic,
                pilcrow.content,
                AsRef::<Branch>::as_ref(&pilcrow.map).id(),
            )
        });
        (
            scan.stories.clone(),
            pilcrows.collect(),
            scan.parents.clone().into_iter().collect(),
        )
    }

    /// The cached scan, checked against a fresh one of the same state.
    fn checked_scan(doc: &EditingDoc) -> Arc<Scan> {
        let txn = doc.yrs_doc().transact();
        let cached = doc.committed_scan(&txn);
        assert_eq!(scan_view(&cached), scan_view(&Scan::new(&txn)));
        cached
    }

    /// Every read-only identity query, answered from the cache and cold.
    fn queries_agree(doc: &EditingDoc) {
        let answers = |cold: bool| {
            let forget = || {
                if cold {
                    *doc.scan_cache.0.lock().unwrap() = None;
                }
            };
            forget();
            let identities = doc.paragraph_identities();
            let anchors: Vec<_> = identities
                .paragraphs
                .iter()
                .map(|identity| {
                    let ParagraphRef::Session { story, para_id } = &identity.paragraph else {
                        unreachable!("no source package is retained");
                    };
                    forget();
                    doc.resolve_paragraph_anchor(&ParagraphAnchor::Session {
                        session_id: identities.session_id.clone(),
                        story: story.clone(),
                        para_id: para_id.clone(),
                    })
                })
                .collect();
            (format!("{identities:?}"), format!("{anchors:?}"))
        };
        checked_scan(doc);
        assert_eq!(answers(false), answers(true));
    }

    #[test]
    fn the_cached_scan_matches_a_fresh_one_across_edits_undo_and_remote_updates() {
        let doc = EditingDoc::new(7);
        doc.create_story("body", "abcd", "Normal", "left").unwrap();
        doc.create_story("hf:rIdHeader", "head", "Normal", "left")
            .unwrap();
        let mut undo = doc.undo_manager();
        let opened = checked_scan(&doc);
        assert!(Arc::ptr_eq(&opened, &checked_scan(&doc)));
        queries_agree(&doc);

        doc.split_paragraph(&ctx(), Position::new("body", 2), None)
            .unwrap();
        let split = checked_scan(&doc);
        assert!(!Arc::ptr_eq(&opened, &split));
        assert_eq!(split.pilcrows.len(), 3);
        queries_agree(&doc);

        doc.persist_paragraph_ids().unwrap();
        let persisted = checked_scan(&doc);
        assert!(!Arc::ptr_eq(&split, &persisted));
        assert!(persisted.pilcrows[0].allocated.is_some());
        queries_agree(&doc);

        assert!(undo.undo());
        assert_eq!(checked_scan(&doc).pilcrows.len(), 2);
        queries_agree(&doc);
        assert!(undo.redo());
        assert_eq!(checked_scan(&doc).pilcrows.len(), 3);
        queries_agree(&doc);

        let remote = EditingDoc::new(9);
        remote
            .apply_update_v1(&doc.encode_state_as_update_v1())
            .unwrap();
        remote
            .split_paragraph(&ctx(), Position::new("body", 1), None)
            .unwrap();
        remote
            .insert_text(
                &ctx(),
                Position::new("hf:rIdHeader", 0),
                "x",
                FormatPolicy::Plain,
            )
            .unwrap();
        let before = checked_scan(&doc);
        doc.apply_update_v1(
            &remote
                .encode_diff_v1(&doc.encode_state_vector_v1())
                .unwrap(),
        )
        .unwrap();
        let merged = checked_scan(&doc);
        assert!(!Arc::ptr_eq(&before, &merged));
        assert_eq!(merged.pilcrows.len(), 4);
        queries_agree(&doc);

        doc.delete_range(&ctx(), StoryRange::new("body", 0, 2))
            .unwrap();
        assert!(!Arc::ptr_eq(&merged, &checked_scan(&doc)));
        queries_agree(&doc);
    }

    #[test]
    fn session_keys_skip_counters_a_restored_client_already_used() {
        let first = EditingDoc::new(7);
        first
            .create_story("body", "abcd", "Normal", "left")
            .unwrap();
        first
            .split_paragraph(&ctx(), Position::new("body", 2), None)
            .unwrap();
        let restored = EditingDoc::new(7);
        restored
            .apply_update_v1(&first.encode_state_as_update_v1())
            .unwrap();
        restored
            .insert_text(&ctx(), Position::new("body", 0), "x", FormatPolicy::Plain)
            .unwrap();
        let split = restored
            .split_paragraph(&ctx(), Position::new("body", 1), None)
            .unwrap();
        let keys: Vec<_> = restored
            .paragraphs("body")
            .unwrap()
            .into_iter()
            .map(|paragraph| paragraph.para_id)
            .collect();
        assert_eq!(keys.len(), 3);
        assert_eq!(keys.iter().collect::<HashSet<_>>().len(), 3);
        assert!(keys.contains(&split.second_para_id));
        restored.persist_paragraph_ids().unwrap();
        let ids: HashSet<_> = ids(&restored)
            .into_iter()
            .map(|(_, id)| id.unwrap())
            .collect();
        assert_eq!(ids.len(), 3);
    }

    #[test]
    fn repair_and_persistence_are_idempotent() {
        let doc = EditingDoc::new(7);
        doc.create_story("body", "abcd", "Normal", "left").unwrap();
        let before = doc.encode_state_vector_v1();
        assert!(doc.repair_paragraph_identities().is_empty());
        assert_eq!(doc.encode_state_vector_v1(), before);
        let report = doc.persist_paragraph_ids().unwrap();
        assert_eq!(report.assignments.len(), 1);
        assert_eq!(report.assignments[0].origin, ParagraphIdOrigin::Persisted);
        assert_eq!(report.diagnostics, [ParagraphIdDiagnostic::NoSourcePackage]);
        doc.delete_range(&ctx(), StoryRange::new("body", 0, 1))
            .unwrap();
        let persisted = doc.encode_state_vector_v1();
        assert!(doc.persist_paragraph_ids().unwrap().assignments.is_empty());
        assert_eq!(doc.encode_state_vector_v1(), persisted);
    }

    #[test]
    fn ownership_keeps_the_stronger_claim_and_ties_break_by_owner() {
        let claimant = |owner: &str, standing| Claimant {
            holder: Holder::Pilcrow(0),
            id: 1,
            text: "00000001".into(),
            owner: owner.into(),
            standing,
            views: Vec::new(),
        };
        let group = [
            claimant("b", Standing::Unpublished),
            claimant("a", Standing::Unpublished),
            claimant("c", Standing::Unowned),
        ];
        assert_eq!(losers(&group, false), (vec![0, 2], false));
        let group = [
            claimant("copy", Standing::Unowned),
            claimant("seed", Standing::Source),
        ];
        assert_eq!(losers(&group, false), (vec![0], false));
        let group = [
            claimant("first", Standing::Source),
            claimant("second", Standing::Source),
        ];
        assert_eq!(losers(&group, false), (vec![], false));
        assert_eq!(losers(&group, true), (vec![1], false));
        let group = [
            claimant("x", Standing::Published),
            claimant("y", Standing::Published),
            claimant("z", Standing::Unpublished),
        ];
        assert_eq!(losers(&group, true), (vec![2], true));
    }

    #[test]
    fn replicas_keep_the_published_claim_when_ids_collide() {
        let base = EditingDoc::new(1);
        base.create_story("body", "one", "Normal", "left").unwrap();
        base.create_story("note", "two", "Normal", "left").unwrap();
        let update = base.encode_state_as_update_v1();
        let (left, right) = (EditingDoc::new(2), EditingDoc::new(3));
        left.apply_update_v1(&update).unwrap();
        right.apply_update_v1(&update).unwrap();
        let body = base.paragraphs("body").unwrap()[0].para_id.clone();
        let note = base.paragraphs("note").unwrap()[0].para_id.clone();
        claim_id(&left, &body, "0000AAAA", false);
        claim_id(&right, &note, "0000AAAA", true);
        let (from_left, from_right) = (
            left.encode_state_as_update_v1(),
            right.encode_state_as_update_v1(),
        );
        left.apply_update_v1(&from_right).unwrap();
        right.apply_update_v1(&from_left).unwrap();
        for doc in [&left, &right] {
            doc.apply_update_v1(&left.encode_state_as_update_v1())
                .unwrap();
            doc.apply_update_v1(&right.encode_state_as_update_v1())
                .unwrap();
        }
        assert_eq!(ids(&left), ids(&right));
        let converged: HashMap<_, _> = ids(&left).into_iter().collect();
        assert_eq!(
            converged[&session("note", &note)].as_deref(),
            Some("0000AAAA")
        );
        let body_id = converged[&session("body", &body)].clone().unwrap();
        assert_ne!(body_id, "0000AAAA");
        let identity = doc_identity(&left, &body);
        assert_eq!(identity.id_origin, Some(ParagraphIdOrigin::Repaired));
    }

    fn doc_identity(doc: &EditingDoc, key: &str) -> ParagraphIdentity {
        doc.paragraph_identities()
            .paragraphs
            .into_iter()
            .find(|identity| matches!(&identity.paragraph, ParagraphRef::Session { para_id, .. } if para_id == key))
            .unwrap()
    }

    #[test]
    fn unpublished_collisions_keep_the_smallest_owner_on_every_replica() {
        let base = EditingDoc::new(1);
        base.create_story("a", "one", "Normal", "left").unwrap();
        base.create_story("b", "two", "Normal", "left").unwrap();
        let update = base.encode_state_as_update_v1();
        let (left, right, late) = (EditingDoc::new(2), EditingDoc::new(3), EditingDoc::new(4));
        for doc in [&left, &right, &late] {
            doc.apply_update_v1(&update).unwrap();
        }
        let a = base.paragraphs("a").unwrap()[0].para_id.clone();
        let b = base.paragraphs("b").unwrap()[0].para_id.clone();
        claim_id(&left, &a, "0000BBBB", false);
        claim_id(&right, &b, "0000BBBB", false);
        let (from_left, from_right) = (
            left.encode_state_as_update_v1(),
            right.encode_state_as_update_v1(),
        );
        late.apply_update_v1(&from_left).unwrap();
        left.apply_update_v1(&from_right).unwrap();
        right.apply_update_v1(&from_left).unwrap();
        late.apply_update_v1(&right.encode_state_as_update_v1())
            .unwrap();
        late.apply_update_v1(&left.encode_state_as_update_v1())
            .unwrap();
        for doc in [&left, &right] {
            doc.apply_update_v1(&late.encode_state_as_update_v1())
                .unwrap();
        }
        let keeper = a.clone().min(b.clone());
        for doc in [&left, &right, &late] {
            let converged: HashMap<_, _> = ids(doc).into_iter().collect();
            let values: HashSet<_> = converged.values().cloned().collect();
            assert_eq!(values.len(), 2);
            let story = if keeper == a { "a" } else { "b" };
            assert_eq!(
                converged[&session(story, &keeper)].as_deref(),
                Some("0000BBBB")
            );
        }
        assert_eq!(ids(&left), ids(&late));
        assert_eq!(ids(&right), ids(&late));
    }

    #[test]
    fn conflicting_saved_claims_are_reported_and_resolve_as_ambiguous() {
        let base = EditingDoc::new(1);
        base.create_story("a", "one", "Normal", "left").unwrap();
        base.create_story("b", "two", "Normal", "left").unwrap();
        let update = base.encode_state_as_update_v1();
        let (left, right) = (EditingDoc::new(2), EditingDoc::new(3));
        left.apply_update_v1(&update).unwrap();
        right.apply_update_v1(&update).unwrap();
        let a = base.paragraphs("a").unwrap()[0].para_id.clone();
        let b = base.paragraphs("b").unwrap()[0].para_id.clone();
        claim_id(&left, &a, "0000CCCC", true);
        claim_id(&right, &b, "0000CCCC", true);
        left.apply_update_v1(&right.encode_state_as_update_v1())
            .unwrap();
        let report = left.persist_paragraph_ids().unwrap();
        assert!(report.assignments.is_empty());
        assert_eq!(
            report.diagnostics,
            [
                ParagraphIdDiagnostic::ConflictingSavedIds {
                    ooxml_para_id: "0000CCCC".into(),
                    paragraphs: vec![session("a", &a), session("b", &b)],
                },
                ParagraphIdDiagnostic::NoSourcePackage,
            ]
        );
        assert!(
            ids(&left)
                .iter()
                .all(|(_, id)| id.as_deref() == Some("0000CCCC"))
        );
    }

    #[test]
    fn a_deleted_paragraph_keeps_its_saved_id_from_an_offline_claim() {
        let base = EditingDoc::new(1);
        base.create_story("body", "abc", "Normal", "left").unwrap();
        base.create_story("note", "n", "Normal", "left").unwrap();
        let update = base.encode_state_as_update_v1();
        let (left, offline) = (EditingDoc::new(2), EditingDoc::new(3));
        left.apply_update_v1(&update).unwrap();
        offline.apply_update_v1(&update).unwrap();
        left.split_paragraph(&ctx(), Position::new("body", 1), None)
            .unwrap();
        let saved = left
            .split_paragraph(&ctx(), Position::new("body", 3), None)
            .unwrap()
            .first_para_id;
        let id = doc_identity(&left, &saved).ooxml_para_id.unwrap();
        assert!(
            left.record_saved_paragraph_ids(&[(saved.clone(), id.clone())])
                .is_empty()
        );
        left.delete_range(&ctx(), StoryRange::new("body", 1, 3))
            .unwrap();
        assert!(
            ids(&left)
                .iter()
                .all(|(_, current)| current.as_deref() != Some(id.as_str()))
        );

        let note = base.paragraphs("note").unwrap()[0].para_id.clone();
        claim_id(&offline, &note, &id, false);
        left.apply_update_v1(&offline.encode_state_as_update_v1())
            .unwrap();
        let reassigned = doc_identity(&left, &note);
        assert_ne!(reassigned.ooxml_para_id.as_deref(), Some(id.as_str()));
        assert_eq!(reassigned.id_origin, Some(ParagraphIdOrigin::Repaired));
        assert!(
            ids(&left)
                .iter()
                .all(|(_, current)| current.as_deref() != Some(id.as_str()))
        );
    }

    #[test]
    fn a_hydrated_replica_never_reuses_a_deleted_paragraph_key() {
        let first = EditingDoc::new(7);
        first.create_story("body", "abc", "Normal", "left").unwrap();
        first
            .split_paragraph(&ctx(), Position::new("body", 1), None)
            .unwrap();
        let deleted = first
            .split_paragraph(&ctx(), Position::new("body", 3), None)
            .unwrap()
            .first_para_id;
        first
            .delete_range(&ctx(), StoryRange::new("body", 1, 3))
            .unwrap();
        let stale = ParagraphAnchor::Session {
            session_id: first.session_id(),
            story: "body".into(),
            para_id: deleted.clone(),
        };
        assert_eq!(
            first.resolve_paragraph_anchor(&stale),
            AnchorResolution::Missing
        );

        let hydrated = EditingDoc::new(7);
        hydrated
            .apply_update_v1(&first.encode_state_as_update_v1())
            .unwrap();
        let split = hydrated
            .split_paragraph(&ctx(), Position::new("body", 1), None)
            .unwrap();
        assert_ne!(split.second_para_id, deleted);
        assert_eq!(
            hydrated.resolve_paragraph_anchor(&stale),
            AnchorResolution::Missing
        );
    }

    #[test]
    fn a_save_reports_captured_ids_the_live_session_reassigned() {
        let base = EditingDoc::new(1);
        base.create_story("a", "one", "Normal", "left").unwrap();
        base.create_story("b", "two", "Normal", "left").unwrap();
        let update = base.encode_state_as_update_v1();
        let (left, right) = (EditingDoc::new(2), EditingDoc::new(3));
        left.apply_update_v1(&update).unwrap();
        right.apply_update_v1(&update).unwrap();
        let a = base.paragraphs("a").unwrap()[0].para_id.clone();
        let b = base.paragraphs("b").unwrap()[0].para_id.clone();
        claim_id(&left, &a, "0000DDDD", false);
        claim_id(&left, &b, "0000EEEE", false);
        let captured = vec![
            (a.clone(), "0000DDDD".to_owned()),
            (b.clone(), "0000EEEE".to_owned()),
        ];
        claim_id(&right, &b, "0000DDDD", true);
        left.apply_update_v1(&right.encode_state_as_update_v1())
            .unwrap();
        assert_ne!(
            doc_identity(&left, &a).ooxml_para_id.as_deref(),
            Some("0000DDDD")
        );

        assert_eq!(left.record_saved_paragraph_ids(&captured), captured);
        let txn = left.yrs_doc().transact();
        assert!(!claim(&claims(&txn), "0000DDDD", &a).unwrap().published);
        drop(txn);
        let current = doc_identity(&left, &a).ooxml_para_id.unwrap();
        assert!(
            left.record_saved_paragraph_ids(&[(a.clone(), current.clone())])
                .is_empty()
        );
        let txn = left.yrs_doc().transact();
        assert!(claim(&claims(&txn), &current, &a).unwrap().published);
    }

    #[test]
    fn recording_saved_ids_reports_moved_and_taken_pairs_and_publishes_the_rest() {
        let base = EditingDoc::new(1);
        for story in ["edited", "moved", "taken", "taker", "first", "second"] {
            base.create_story(story, "one", "Normal", "left").unwrap();
        }
        base.create_story("body", "abc", "Normal", "left").unwrap();
        let update = base.encode_state_as_update_v1();
        let (left, right) = (EditingDoc::new(2), EditingDoc::new(3));
        left.apply_update_v1(&update).unwrap();
        right.apply_update_v1(&update).unwrap();
        let key = |story: &str| base.paragraphs(story).unwrap()[0].para_id.clone();
        let (edited, moved, taken, taker, first, second) = (
            key("edited"),
            key("moved"),
            key("taken"),
            key("taker"),
            key("first"),
            key("second"),
        );

        claim_id(&left, &edited, "0000E001", false);
        left.insert_text(
            &ctx(),
            Position::new("edited", 0),
            "typed",
            FormatPolicy::Plain,
        )
        .unwrap();
        left.split_paragraph(&ctx(), Position::new("body", 1), None)
            .unwrap();
        let deleted = left
            .split_paragraph(&ctx(), Position::new("body", 3), None)
            .unwrap()
            .first_para_id;
        let deleted_id = doc_identity(&left, &deleted).ooxml_para_id.unwrap();
        left.delete_range(&ctx(), StoryRange::new("body", 1, 3))
            .unwrap();
        claim_id(&left, &moved, "0000B001", false);
        claim_id(&left, &moved, "0000B002", false);
        claim_id(&left, &taken, "0000C001", false);
        claim_id(&right, &taker, "0000C001", true);
        claim_id(&right, &first, "0000D001", true);
        claim_id(&left, &second, "0000D001", true);
        left.apply_update_v1(&right.encode_state_as_update_v1())
            .unwrap();
        assert_ne!(
            doc_identity(&left, &taken).ooxml_para_id.as_deref(),
            Some("0000C001")
        );
        assert_eq!(
            doc_identity(&left, &first).ooxml_para_id.as_deref(),
            Some("0000D001")
        );
        assert_eq!(
            doc_identity(&left, &second).ooxml_para_id.as_deref(),
            Some("0000D001")
        );

        let saved = vec![
            (edited.clone(), "0000E001".to_owned()),
            (deleted.clone(), deleted_id.clone()),
            (moved.clone(), "0000B001".to_owned()),
            (taken.clone(), "0000C001".to_owned()),
            (first.clone(), "0000D001".to_owned()),
            (second.clone(), "0000D001".to_owned()),
            (first.clone(), "0000D001".to_owned()),
        ];
        let expected = vec![
            (moved.clone(), "0000B001".to_owned()),
            (taken.clone(), "0000C001".to_owned()),
        ];
        assert_eq!(left.record_saved_paragraph_ids(&saved), expected);

        let published = |id: &str, owner: &str| {
            let txn = left.yrs_doc().transact();
            claim(&claims(&txn), id, owner).unwrap().published
        };
        assert!(published("0000E001", &edited));
        assert!(published(&deleted_id, &deleted));
        assert!(!published("0000B001", &moved));
        assert!(!published("0000B002", &moved));
        assert!(!published("0000C001", &taken));
        assert!(published("0000C001", &taker));
        assert!(published("0000D001", &first));
        assert!(published("0000D001", &second));

        let before = left.encode_state_vector_v1();
        assert_eq!(left.record_saved_paragraph_ids(&saved), expected);
        assert_eq!(left.encode_state_vector_v1(), before);
    }

    #[test]
    fn a_saved_id_another_uncaptured_holder_shares_is_taken_without_moving() {
        let base = EditingDoc::new(1);
        for story in ["first", "second", "other"] {
            base.create_story(story, "one", "Normal", "left").unwrap();
        }
        let update = base.encode_state_as_update_v1();
        let (left, right) = (EditingDoc::new(2), EditingDoc::new(3));
        left.apply_update_v1(&update).unwrap();
        right.apply_update_v1(&update).unwrap();
        let key = |story: &str| base.paragraphs(story).unwrap()[0].para_id.clone();
        let (first, second, other) = (key("first"), key("second"), key("other"));
        claim_id(&right, &first, "0000D001", true);
        claim_id(&left, &second, "0000D001", true);
        claim_id(&left, &other, "0000E001", false);
        left.apply_update_v1(&right.encode_state_as_update_v1())
            .unwrap();
        for holder in [&first, &second] {
            assert_eq!(
                doc_identity(&left, holder).ooxml_para_id.as_deref(),
                Some("0000D001")
            );
        }
        let published = |id: &str, owner: &str| {
            let txn = left.yrs_doc().transact();
            claim(&claims(&txn), id, owner).unwrap().published
        };

        let taken_only = vec![
            (first.clone(), "0000D001".to_owned()),
            (other.clone(), "0000E001".to_owned()),
        ];
        assert_eq!(
            left.record_saved_paragraph_ids(&taken_only),
            [(first.clone(), "0000D001".to_owned())]
        );
        assert!(published("0000D001", &first));
        assert!(published("0000D001", &second));
        assert!(published("0000E001", &other));

        let before = left.encode_state_vector_v1();
        let both = vec![
            (first.clone(), "0000D001".to_owned()),
            (second.clone(), "0000D001".to_owned()),
        ];
        assert!(left.record_saved_paragraph_ids(&both).is_empty());
        assert!(published("0000D001", &first));
        assert!(published("0000D001", &second));
        assert_eq!(left.encode_state_vector_v1(), before);
    }

    #[test]
    fn a_synthetic_paragraph_is_promoted_by_authoring_into_it() {
        let doc = EditingDoc::new(7);
        doc.create_story("body", "", "Normal", "left").unwrap();
        {
            let mut txn = doc.yrs_doc().transact_mut();
            let story = story_ref(&txn, "body").unwrap();
            let (_, map) = crate::next_pilcrow(&story, &txn, 0).unwrap();
            map.insert(&mut txn, PARA_ORIGIN, SYNTHETIC);
        }
        assert_eq!(
            doc.paragraph_identities().paragraphs[0].origin,
            ParagraphOrigin::Synthetic
        );
        assert!(doc.persist_paragraph_ids().unwrap().assignments.is_empty());
        doc.insert_text(
            &ctx(),
            Position::new("body", 0),
            "typed",
            FormatPolicy::Plain,
        )
        .unwrap();
        let identity = &doc.paragraph_identities().paragraphs[0];
        assert_eq!(identity.origin, ParagraphOrigin::Authored);
        assert_eq!(identity.id_origin, Some(ParagraphIdOrigin::Authored));
        assert!(identity.ooxml_para_id.is_some());
    }

    #[test]
    fn bare_wasm_opening_distinguishes_seeded_packages_at_the_same_counter() {
        let open = |text| {
            let bytes = save_seed_package(&format!("<w:p><w:r><w:t>{text}</w:t></w:r></w:p>"));
            let document = EditingDoc::new(1);
            crate::seed_from_docx(&document, &bytes).unwrap();
            document
        };
        let hello = open("Hello");
        let sorry = open("Sorry");
        let hello_hash = hello.opening_package_hash();
        let sorry_hash = sorry.opening_package_hash();
        assert_ne!(hello_hash, 0);
        assert_ne!(sorry_hash, 0);
        assert_ne!(hello_hash, sorry_hash);

        assert_ne!(
            bare_wasm_entropy(0, Some(&hello)),
            bare_wasm_entropy(0, Some(&sorry))
        );
        let nonce = |document: &EditingDoc, entropy| {
            crate::batch::mix_nonce(
                document.client_id(),
                0,
                document.bare_wasm_version_entropy(entropy),
                0,
            )
        };
        assert_ne!(nonce(&hello, 0), nonce(&sorry, 0));
        assert_ne!(nonce(&hello, hello_hash), nonce(&sorry, sorry_hash));
    }

    #[test]
    fn session_ids_identify_the_replicated_opening() {
        let first = EditingDoc::new(7);
        first.create_story("body", "a", "Normal", "left").unwrap();
        first.begin_opening(None);
        let replica = EditingDoc::new(8);
        replica
            .apply_update_v1(&first.encode_state_as_update_v1())
            .unwrap();
        assert_eq!(first.session_id(), replica.session_id());
        let again = EditingDoc::new(7);
        again.create_story("body", "a", "Normal", "left").unwrap();
        again.begin_opening(None);
        assert_ne!(again.session_id(), first.session_id());
    }
}
