use std::borrow::Cow;
use std::collections::{BTreeMap, BTreeSet, HashMap, HashSet};
use std::fmt;
use std::hash::{DefaultHasher, Hash as _, Hasher as _};
use std::sync::{Arc, Mutex, OnceLock};

use docx_parse::builtin_table_styles::builtin_table_styles;
use docx_parse::serializer::{XmlWriter, escape_xml, js_number};
use ooxml_opc::PackageBytes;
use serde::de::{MapAccess, SeqAccess, Visitor};
use serde::{Deserialize, Serialize};
use serde_json::{Map, Value, json};
use yrs::types::Attrs;
use yrs::{
    Any, Array as _, Assoc, BranchID, ID, IndexedSequence, Map as YrsMap, Out, ReadTxn,
    StickyIndex, Text as _, TextRef, Transact,
};

use crate::control_source::safety_key;
use crate::identity::{
    OOXML_PARA_ID, PARA_ORIGIN, SOURCE_PARA_ID, SYNTHETIC, SeededParagraph, SourceIndex,
    SourcePackage, SourcePartInput, SourceStory, SourceStoryKind,
};
use crate::list_marker::{LEVELS, numbering_level};
use crate::ops::{paragraph::ParagraphRecord, text::OverlayRun};
use crate::script_fonts::ScriptFontUse;
use crate::structured::source::{
    CellLayout, CommentWrites, DOCUMENT_PART, InlineRecord, InlineSource, Pin, Provenance,
    RawSource, ReadSource, RelationshipTarget, Relocated, Represented, RowLayout, SourceMerge,
    SourceParts, Step, TableLayout, Witness, story_root,
};
use crate::structured::{BreakType, Revision, RevisionKind, StoryKind};
use crate::{EditCtx, EditingDoc, RawOp};

type JsonObject = BTreeMap<String, Value>;
pub(crate) type PatchTableStyles = BTreeMap<String, (Option<Value>, Option<Value>)>;
pub(crate) const CELL_EDGE_CONTEXTUAL_SPACING: &str = "cellEdgeContextualSpacing";

/// Marks state seeded with sequence metadata. State written before sequence numbering
/// lacks this key and keeps cached SEQ results.
pub(crate) const OPAQUE_SEQUENCES: &str = "opaqueSequences";

/// `_kind` of the embed a kept inline element holding content seeds as: its `xml` is written back
/// as it was, and it shows and searches as nothing.
pub(crate) const RAW_INLINE_KIND: &str = "rawInline";

/// Writes the first marker, so a seed keeps the operation ids an earlier seed of the same
/// document gave its stories and session: replicas that seeded it before still converge.
const SEQUENCE_METADATA_CLIENT: u64 = 0x1_0000_05e9;

fn cell_spacing_client(style_id: &str, inherited: bool) -> u64 {
    let hash = style_id
        .bytes()
        .fold(0xcbf2_9ce4_8422_2325_u64, |hash, byte| {
            (hash ^ u64::from(byte)).wrapping_mul(0x0100_0000_01b3)
        });
    (1 << 51) | ((hash & ((1 << 50) - 1)) << 1) | u64::from(inherited)
}

pub(crate) fn seed_opaque_sequences(document: &EditingDoc, names: &[String], seeded: Option<bool>) {
    let mut txn = document.transact_for(&EditCtx::system(""));
    let session = txn
        .get_map(crate::identity::SESSION)
        .expect("session root is declared by EditingDoc::new");
    let previous = session.get(&txn, OPAQUE_SEQUENCES);
    let depth = document.package_depth.get();
    if let Some(seeded) = seeded {
        debug_assert_eq!(seeded, holds_sequence_fields(&txn, depth));
    }
    if previous.is_none()
        && names.is_empty()
        && !seeded.unwrap_or_else(|| holds_sequence_fields(&txn, depth))
    {
        return;
    }
    let mut opaque_sequences: BTreeSet<String> = names.iter().cloned().collect();
    if let Some(Out::Any(Any::Array(previous))) = &previous {
        opaque_sequences.extend(previous.iter().filter_map(|value| match value {
            Any::String(name) => Some(name.to_string()),
            _ => None,
        }));
    }
    let names = Any::Array(
        opaque_sequences
            .into_iter()
            .map(Any::from)
            .collect::<Vec<_>>()
            .into(),
    );
    if previous.is_some() {
        if previous != Some(Out::Any(names.clone())) {
            session.insert(&mut txn, OPAQUE_SEQUENCES, names);
        }
        return;
    }
    drop(txn);
    let update = seed_marker(
        SEQUENCE_METADATA_CLIENT,
        crate::identity::SESSION,
        OPAQUE_SEQUENCES,
        names,
    );
    document
        .apply_verbatim_v1(&update)
        .expect("a one-entry session update applies");
}

pub(crate) fn seed_cell_edge_spacing(document: &EditingDoc, spacing: Option<(&str, bool)>) {
    let entry = spacing.map(|(style_id, inherited)| {
        let value = HashMap::from([
            ("styleId".to_owned(), Any::String(style_id.into())),
            ("inherited".to_owned(), Any::Bool(inherited)),
        ]);
        let client = cell_spacing_client(style_id, inherited);
        (client, Any::Map(value.into()))
    });
    seed_entry(
        document,
        crate::identity::SESSION,
        CELL_EDGE_CONTEXTUAL_SPACING,
        entry,
    );
}

/// Writes `entry`, a value and the client id made from it, so that equal seeds of two peers
/// merge into one. It replaces what an earlier seed wrote, and `None` removes that.
pub(crate) fn seed_entry(
    document: &EditingDoc,
    root: &'static str,
    key: &'static str,
    entry: Option<(u64, Any)>,
) {
    use yrs::updates::decoder::Decode;

    let mut txn = document.transact_for(&EditCtx::system(""));
    let map = txn
        .get_map(root)
        .expect("seeded roots are declared by EditingDoc::new");
    let previous = map.get(&txn, key);
    let Some((client, value)) = entry else {
        if previous.is_some() {
            map.remove(&mut txn, key);
        }
        return;
    };
    if previous.is_none() {
        let update = seed_marker(client, root, key, value.clone());
        txn.apply_update(yrs::Update::decode_v1(&update).unwrap())
            .expect("a one-entry update applies");
    }
    // A removed entry can still win over the one just applied.
    if map.get(&txn, key) != Some(Out::Any(value.clone())) {
        map.insert(&mut txn, key, value);
    }
}

fn seed_marker(client: u64, root: &'static str, key: &'static str, value: Any) -> Vec<u8> {
    let marker = yrs::Doc::with_client_id(client);
    let root = marker.get_or_insert_map(root);
    let mut marker_txn = marker.transact_mut();
    root.insert(&mut marker_txn, key, value);
    marker_txn.encode_update_v1()
}

/// Whether a story embeds anything that names a SEQ field (a field instruction, nested
/// sequence names, shape text). A document without one seeds exactly as before.
fn holds_sequence_fields<T: ReadTxn>(txn: &T, depth: usize) -> bool {
    let Some(stories) = txn.get_map(crate::STORIES) else {
        return false;
    };
    let mut pending: Vec<Out> = crate::live_stories(&stories, txn)
        .map(|(_, value)| value)
        .collect();
    let mut anys: Vec<Any> = Vec::new();
    while let Some(value) = pending.pop() {
        match value {
            Out::YText(text) => pending.extend(
                text.diff(txn, yrs::types::text::YChange::identity)
                    .into_iter()
                    .map(|chunk| chunk.insert)
                    .filter(|insert| !matches!(insert, Out::Any(Any::String(_)))),
            ),
            Out::YMap(map) => pending.extend(map.iter(txn).map(|(_, value)| value)),
            Out::YArray(array) => pending.extend(array.iter(txn)),
            Out::Any(any) => anys.push(any),
            _ => {}
        }
    }
    for any in &anys {
        let mut values = vec![any];
        while let Some(value) = values.pop() {
            match value {
                Any::String(text) if names_sequence(text, depth) => return true,
                Any::Array(items) => values.extend(items.iter()),
                Any::Map(entries) => values.extend(entries.values()),
                _ => {}
            }
        }
    }
    false
}

/// Whether the embed values a fresh seed writes hold a string with SEQ, as
/// [`holds_sequence_fields`] reads them back; `None` for ops a seed never writes.
fn seeded_sequence_fields<'a>(
    ops: impl IntoIterator<Item = &'a RawOp>,
    depth: usize,
) -> Option<bool> {
    let mut found = false;
    for op in ops {
        match op {
            RawOp::InsertEmbed { kind, payload, .. } if !found => {
                let pilcrow = kind == crate::PILCROW_KIND;
                let mut values: Vec<&Any> = payload
                    .iter()
                    .filter(|(key, _)| {
                        !pilcrow
                            || !matches!(key.as_str(), OOXML_PARA_ID | SOURCE_PARA_ID | PARA_ORIGIN)
                    })
                    .map(|(_, value)| value)
                    .collect();
                found =
                    !payload.iter().any(|(key, _)| key == crate::KIND_KEY) && kind.contains("SEQ");
                while !found && let Some(value) = values.pop() {
                    match value {
                        Any::String(text) => found = names_sequence(text, depth),
                        Any::Array(items) => values.extend(items.iter()),
                        Any::Map(entries) => values.extend(entries.values()),
                        _ => {}
                    }
                }
            }
            RawOp::Insert { .. } | RawOp::Format { .. } | RawOp::InsertEmbed { .. } => {}
            RawOp::SetComment { .. } | RawOp::RemoveComment { .. } | RawOp::SetRawMark { .. } => {}
            RawOp::Delete { .. } | RawOp::SetEmbedAttr { .. } => return None,
        }
    }
    Some(found)
}

/// Whether an embed string names SEQ, leaving out the run a complex field keeps as read.
fn names_sequence(text: &str, depth: usize) -> bool {
    if !text.contains("SEQ") {
        return false;
    }
    if !text.contains("\"sourceRunXml\"") {
        return true;
    }
    let Ok(mut value) = docx_parse::json::reparse_scanned_model::<Value>(text, depth) else {
        return true;
    };
    drop_field_runs(&mut value);
    value.to_string().contains("SEQ")
}

fn drop_field_runs(value: &mut Value) {
    match value {
        Value::Object(object) => {
            object.remove("sourceRunXml");
            object.values_mut().for_each(drop_field_runs);
        }
        Value::Array(items) => items.iter_mut().for_each(drop_field_runs),
        _ => {}
    }
}

/// A parsed node's `w:p` occurrence in its part: read for identity, never seeded.
const SOURCE_ORDINAL: &str = "sourceOrdinal";

#[derive(Clone)]
struct Mark {
    name: String,
    attrs: Vec<(String, Value)>,
}

#[derive(Clone)]
enum UnitContent {
    Text(String),
    Embed { kind: String, payload: JsonObject },
}

#[derive(Clone)]
struct InlineUnit {
    content: UnitContent,
    attrs: JsonObject,
    pm_size: u32,
    marks: Vec<Mark>,
    direct_formatting: Option<Arc<Value>>,
}

#[derive(Debug, PartialEq, Eq)]
struct CommentMark {
    unit: usize,
    start: bool,
    id: String,
}

struct StoryPlan {
    story_id: String,
    units: Vec<InlineUnit>,
    comment_marks: Vec<CommentMark>,
    raw_marks: Vec<RawMark>,
    comment_coverage: Vec<(String, Vec<(u32, u32)>)>,
    /// How many units [`StoryPlan::width`] has measured, and their width.
    measured: (usize, u32),
}

impl StoryPlan {
    /// The story index the next unit gets.
    fn width(&mut self) -> u32 {
        let (count, width) = self.measured;
        let width = width + self.units[count..].iter().map(unit_width).sum::<u32>();
        self.measured = (self.units.len(), width);
        width
    }
}

struct ProjectedCell<'a> {
    last_line: Option<MergedLine>,
    paragraph_formatting: Option<Value>,
    run_formatting: Option<Value>,
    attrs: JsonObject,
    content: Cow<'a, [Value]>,
}

struct ProjectedRow<'a> {
    attrs: JsonObject,
    cells: Vec<ProjectedCell<'a>>,
}

struct ProjectedTable<'a> {
    attrs: JsonObject,
    rows: Vec<ProjectedRow<'a>>,
}

#[derive(Clone, Copy)]
struct StoryOptions {
    include_page_breaks: bool,
    append_body_tail: bool,
    seed_comments: bool,
}

struct LoweringContext {
    package_depth: usize,
    styles: StyleResolver,
    theme: Option<Value>,
    source_json: Arc<BTreeMap<String, String>>,
    plans: Vec<StoryPlan>,
    compatibility_mode: u8,
    /// The root story being lowered, for [`Self::paragraphs`].
    root: String,
    /// Every lowered paragraph in document order, nested stories in place.
    paragraphs: Vec<SeededParagraph>,
    opaque_sequences: Vec<String>,
    source: SourceStructure,
    provenance: Provenance,
    /// Each source story's steps from its part's root element.
    locators: HashMap<String, Vec<Step>>,
}

/// A story's source blocks as the save projection sees them when it puts raw XML back: each raw
/// block goes in front of the first following source paragraph that still exists.
#[derive(Serialize, Deserialize)]
#[serde(deny_unknown_fields)]
enum SourceBlock {
    Raw,
    Bookmark,
    /// A paragraph with a source id, which a raw block can be restored in front of.
    Anchor(String),
    /// A table, control or id-less paragraph, which that search skips over.
    Other,
}

/// Where the save projection puts a raw XML block back.
pub(crate) enum Restoration {
    /// In front of this live paragraph, where the source had it.
    Before(String),
    /// In front of a later paragraph, past blocks the source had after it.
    Displaced,
    /// By position, as no source paragraph follows it any more.
    Unanchored,
}

/// Source structure the story stream does not carry, retained for batch planning.
#[derive(Default, Serialize, Deserialize)]
#[serde(deny_unknown_fields)]
struct SourceStructure {
    #[serde(default, skip_serializing_if = "BTreeMap::is_empty")]
    font_alternates: BTreeMap<String, Vec<String>>,
    /// Source block order of the stories that hold raw XML blocks.
    #[serde(with = "crate::peer_bootstrap::sorted_map")]
    blocks: HashMap<String, Vec<SourceBlock>>,
    /// Paragraphs whose runs carry tracked formatting changes.
    #[serde(with = "crate::peer_bootstrap::sorted_set")]
    run_revisions: HashSet<(String, String)>,
    #[serde(
        default,
        skip_serializing_if = "HashMap::is_empty",
        with = "crate::peer_bootstrap::sorted_map"
    )]
    restyle_runs: HashMap<(String, String), Vec<Value>>,
    #[serde(skip)]
    seeded_content: HashMap<String, (u32, u32)>,
    #[serde(skip)]
    body_inline_slots: HashMap<String, BTreeMap<u32, BodyInlineSlot>>,
    #[serde(skip)]
    body_paragraph_properties: HashMap<String, BTreeMap<String, Any>>,
    #[serde(skip)]
    raw_marks: HashMap<String, Any>,
    /// Merged cells whose last row gives them another bottom line than the row they start in, by
    /// story. Never shared: the borders in the document stay those of the first row.
    #[serde(skip)]
    merged_lines: HashMap<String, MergedLine>,
    #[serde(skip)]
    patch_table_styles: PatchTableStyles,
    /// Whether the file was read here, so that the styles above are all there are.
    #[serde(skip)]
    patch_table_styles_read: bool,
    /// Cell stories whose source turns `w:noWrap` off, which no version stores in the document.
    #[serde(skip)]
    no_wrap_off: HashSet<String>,
}

/// The bottom side that the last row of a merged cell gives it, null for none.
struct MergedLine {
    last: Any,
    /// What the cell and its table were opened with: its borders and [`table_shape`].
    borders: Any,
    shape: u32,
}

/// Which cells each row of a table has, by story, and how many columns and rows they span, as one
/// number.
pub(crate) fn table_shape<Story: AsRef<str>>(
    rows: impl Iterator<Item = impl Iterator<Item = (Story, [Option<f64>; 2])>>,
) -> u32 {
    let mut hasher = DefaultHasher::new();
    for row in rows {
        for (story, spans) in row {
            let spans = spans.map(|span| span.unwrap_or(1.0) as u32);
            (story.as_ref(), spans).hash(&mut hasher);
        }
        0u8.hash(&mut hasher);
    }
    hasher.finish() as u32
}

pub(crate) fn any_maps(value: Option<&Any>) -> impl Iterator<Item = &HashMap<String, Any>> {
    let values = match value {
        Some(Any::Array(values)) => values.as_ref(),
        _ => &[],
    };
    values.iter().filter_map(|value| match value {
        Any::Map(map) => Some(map.as_ref()),
        _ => None,
    })
}

pub(crate) fn any_text<'a>(map: &'a HashMap<String, Any>, key: &str) -> Option<&'a str> {
    match map.get(key) {
        Some(Any::String(value)) => Some(value),
        _ => None,
    }
}

struct BodyInlineSlot {
    node: usize,
    run_item: Option<usize>,
    field_payload: Option<BTreeMap<String, Any>>,
    attributes: BTreeMap<String, Any>,
}

const RETAINED_PARAGRAPH_PROPERTIES: [&str; 3] = ["tabs", "borders", "shading"];

fn builtin_name(style_id: &str) -> Option<&'static str> {
    let style_id = builtin_id(style_id);
    builtin_table_styles()
        .iter()
        .find(|builtin| builtin.style.style_id == style_id)
        .and_then(|builtin| builtin.style.name.as_deref())
}

/// Word's id of the built-in style that `style_id` stands for: a document whose tables name that id
/// without a definition takes the style under the id with `_` and a number after it.
fn builtin_id(style_id: &str) -> &str {
    match style_id.rsplit_once('_') {
        Some((id, number))
            if !number.is_empty() && number.bytes().all(|byte| byte.is_ascii_digit()) =>
        {
            id
        }
        _ => style_id,
    }
}

/// Package context retained after lowering, for planning host edits and exporting in Rust.
#[derive(Serialize, Deserialize)]
#[serde(deny_unknown_fields)]
pub(crate) struct SourceMetadata {
    styles: StyleResolver,
    structure: SourceStructure,
    read: ReadSource,
    #[serde(skip)]
    peer_patch_table_styles: OnceLock<PatchTableStyles>,
    #[serde(skip)]
    patch_paragraph_styles: OnceLock<Option<PatchParagraphStyles>>,
    /// The styles with Word's built-in table styles, for a table that names one the file lacks.
    #[serde(skip)]
    builtin_styles: OnceLock<StyleResolver>,
    #[serde(skip)]
    pub(crate) preview_shape_sources: Option<crate::bridge::GroupPictureSources>,
    /// What an opening leaves for who joins; see [`SourceIndex::field_source`].
    #[serde(skip)]
    pub(crate) field_source: Option<(String, crate::identity::Fills)>,
}

struct PatchParagraphStyles {
    defaults_supported: bool,
    unsupported: BTreeSet<String>,
    numbered_defaults_supported: bool,
    numbered_styles: BTreeMap<String, bool>,
}

impl PatchParagraphStyles {
    fn from_source(source: &SourceIndex) -> Option<Self> {
        let limits = docx_parse::ParseLimits::default();
        let parts =
            ooxml_opc::unzip_parts_where(&source.bytes(), limits.max_xml_bytes as u64, |name| {
                name.eq_ignore_ascii_case("word/styles.xml")
            })
            .ok()?;
        let (name, bytes) = parts.first()?;
        let mut budget = docx_parse::ParseBudget::new(&limits);
        let xml = docx_parse::xml::parse_xml(bytes, name, &mut budget).ok()?;
        let root = xml.root()?;
        let supported = |properties: Option<&docx_parse::XmlElement>| {
            properties.is_none_or(|properties| {
                properties.child_elements().all(|property| {
                    property.namespace_prefix() == Some("w")
                        && matches!(
                            property.local_name(),
                            "jc" | "outlineLvl"
                                | "spacing"
                                | "ind"
                                | "keepNext"
                                | "keepLines"
                                | "widowControl"
                                | "pageBreakBefore"
                                | "contextualSpacing"
                                | "pBdr"
                                | "rPr"
                        )
                })
            })
        };
        let defaults = root
            .child("w", "docDefaults")
            .and_then(|defaults| defaults.child("w", "pPrDefault"))
            .and_then(|defaults| defaults.child("w", "pPr"));
        let run_defaults = root
            .child("w", "docDefaults")
            .and_then(|defaults| defaults.child("w", "rPrDefault"));
        let mut numbered_styles = BTreeMap::new();
        for style in root.children_named("w", "style") {
            if let Some(id) = style.attribute(Some("w"), "styleId") {
                let supported = numbered_style_properties_supported(Some(style));
                *numbered_styles.entry(id.to_owned()).or_insert(true) &= supported;
            }
        }
        let unsupported = root
            .children_named("w", "style")
            .filter(|style| !supported(style.child("w", "pPr")))
            .filter_map(|style| style.attribute(Some("w"), "styleId").map(str::to_owned))
            .collect();
        Some(Self {
            defaults_supported: supported(defaults),
            unsupported,
            numbered_defaults_supported: numbered_paragraph_properties_supported(defaults)
                && numbered_style_properties_supported(run_defaults),
            numbered_styles,
        })
    }
}

fn numbered_run_properties_supported(run: &docx_parse::XmlElement) -> bool {
    run.child_elements().all(|property| {
        property.namespace_prefix() == Some("w")
            && matches!(property.local_name(), "b" | "i" | "sz" | "lang")
    })
}

fn numbered_paragraph_properties_supported(properties: Option<&docx_parse::XmlElement>) -> bool {
    properties.is_none_or(|properties| {
        properties.child_elements().all(|property| {
            property.namespace_prefix() == Some("w")
                && match property.local_name() {
                    "rPr" => numbered_run_properties_supported(property),
                    "contextualSpacing"
                    | "ind"
                    | "keepLines"
                    | "keepNext"
                    | "numPr"
                    | "outlineLvl"
                    | "pBdr"
                    | "shd"
                    | "snapToGrid"
                    | "spacing"
                    | "suppressAutoHyphens"
                    | "suppressLineNumbers"
                    | "tabs" => true,
                    _ => false,
                }
        })
    })
}

fn numbered_style_properties_supported(style: Option<&docx_parse::XmlElement>) -> bool {
    style.is_none_or(|style| {
        style
            .children_named("w", "rPr")
            .all(numbered_run_properties_supported)
            && style
                .children_named("w", "pPr")
                .all(|properties| numbered_paragraph_properties_supported(Some(properties)))
    })
}

fn bounded_insert_numbering(
    numbering: &docx_parse::NumberingMap,
    properties: &docx_parse::NumberingProperties,
) -> Option<()> {
    const MAX_DEFINITIONS: usize = 256;
    const MAX_LEVEL_TEXT_BYTES: usize = 256;

    let num_id = properties.num_id.filter(|id| *id != 0.0)?;
    let ilvl = properties.ilvl.unwrap_or(0.0);
    numbering_level(ilvl)?;
    if numbering.definitions.nums.len() > MAX_DEFINITIONS
        || numbering.definitions.abstract_nums.len() > MAX_DEFINITIONS
    {
        return None;
    }
    let instance = numbering.get_instance(num_id)?;
    let overrides = instance.level_overrides.as_deref().unwrap_or_default();
    let abstract_numbering = numbering.get_abstract(instance.abstract_num_id)?;
    if overrides.len() > LEVELS
        || abstract_numbering.levels.len() > LEVELS
        || (abstract_numbering.levels.is_empty()
            && abstract_numbering
                .num_style_link
                .as_ref()
                .is_some_and(|link| !link.is_empty()))
    {
        return None;
    }
    let level = |ilvl| {
        overrides
            .iter()
            .find(|value| value.ilvl == ilvl)
            .and_then(|value| value.lvl.as_ref())
            .or_else(|| numbering.get_abstract_level(instance.abstract_num_id, ilvl))
    };
    level(ilvl)?;
    (0..LEVELS)
        .all(|ilvl| {
            level(ilvl as f64).is_none_or(|level| level.lvl_text.len() <= MAX_LEVEL_TEXT_BYTES)
        })
        .then_some(())
}

/// A paragraph's style-derived pilcrow properties and run formatting.
pub(crate) struct StyledParagraph {
    pub properties: Vec<(String, Any)>,
    pub run: Vec<(String, Any)>,
}

/// Pilcrow keys seeded from direct formatting with a paragraph-style fallback.
pub(crate) const STYLE_FALLBACK_KEYS: [&str; 24] = [
    "alignment",
    "spaceBefore",
    "spaceAfter",
    "spaceBeforeLines",
    "spaceAfterLines",
    "beforeAutospacing",
    "afterAutospacing",
    "lineSpacing",
    "lineSpacingRule",
    "indentRight",
    "borders",
    "shading",
    "tabs",
    "pageBreakBefore",
    "keepNext",
    "keepLines",
    "widowControl",
    "contextualSpacing",
    "snapToGrid",
    "autoSpaceDE",
    "autoSpaceDN",
    "adjustRightInd",
    "outlineLevel",
    "bidi",
];

/// Every pilcrow key a seeded paragraph resolves through its style.
pub(crate) fn style_resolved_keys() -> impl Iterator<Item = &'static str> {
    STYLE_FALLBACK_KEYS.into_iter().chain([
        "spacingExplicit",
        "indentLeft",
        "indentFirstLine",
        "hangingIndent",
        "defaultTextFormatting",
    ])
}

/// The sides of a `cellMargins` value in twips, `[top, right, bottom, left]`,
/// with `start`/`end` read as left/right (right/left in a `bidi` table).
pub(crate) fn cell_margin_sides(margins: Option<&Value>, bidi: bool) -> [Option<f64>; 4] {
    let margins = margins.filter(|margins| !margins.is_null());
    let (logical_left, logical_right) = if bidi {
        ("end", "start")
    } else {
        ("start", "end")
    };
    let side = |keys: &[&str]| {
        keys.iter().find_map(|key| {
            let side = field(margins, key);
            field(side, "value")
                .or(side)
                .and_then(Value::as_f64)
                .filter(|value| value.is_finite() && *value >= 0.0)
        })
    };
    [
        side(&["top"]),
        side(&["right", logical_right]),
        side(&["bottom"]),
        side(&["left", logical_left]),
    ]
}

/// A table's style resolved for cells the seed never projected.
pub(crate) struct UnseededTableStyle<'a> {
    styles: &'a StyleResolver,
    table: Value,
    theme: Option<Value>,
    columns: usize,
    edge_columns: usize,
}

impl UnseededTableStyle<'_> {
    /// The borders and background color the table's style gives the cell in grid columns
    /// `start_column..end_column` of row `row_index`, as seeding projects them.
    pub(crate) fn cell(
        &self,
        row_index: usize,
        start_column: usize,
        end_column: usize,
        rowspan: usize,
    ) -> (Option<Value>, Option<String>) {
        let table = &self.table;
        let formatting = field(Some(table), "formatting");
        let (style, borders) = table_style_borders(formatting, self.styles);
        let rows = array(field(Some(table), "rows")).len();
        let outer = cell_outer_edges(rows, row_index, start_column, end_column, self.edge_columns);
        let style_cell = table_cell_style_properties(
            table,
            style,
            row_index,
            start_column,
            end_column,
            self.columns,
            rowspan,
            outer,
        );
        let mut attrs = project_cell(
            &json!({}),
            CellOptions {
                is_header: false,
                rowspan,
                grid_width: None,
                first_row: outer[0],
                last_row: outer[1],
                first_column: outer[2],
                last_column: outer[3],
                table_borders: borders,
                style_cell: style_cell.as_ref(),
                default_margins: None,
                row_margins: false,
                theme: self.theme.as_ref(),
                table_bidi: truthy(field(formatting, "bidi")),
            },
        )
        .attrs;
        let background = attrs
            .remove("backgroundColor")
            .and_then(|value| value.as_str().map(str::to_owned));
        (attrs.remove("borders"), background)
    }

    /// Whether the table's style turns on `key` of its `trPr` or `tcPr` for the cell in grid columns
    /// `start_column..end_column` of row `row_index`. `trPr` takes only the parts for whole rows.
    pub(crate) fn turns_on(
        &self,
        properties: &str,
        key: &str,
        row_index: usize,
        start_column: usize,
        end_column: usize,
        rowspan: usize,
    ) -> bool {
        let (style, _) = table_style_borders(field(Some(&self.table), "formatting"), self.styles);
        let parts = array(field(style, "tblStylePr"));
        // Cell anchors include the leading skip. The region helper takes row-relative columns.
        let skip = array(field(Some(&self.table), "rows"))
            .get(row_index)
            .map_or(0, row_grid_before);
        table_style_regions(
            &self.table,
            style,
            row_index,
            start_column.saturating_sub(skip),
            end_column.saturating_sub(skip),
            self.columns,
            rowspan,
        )
        .into_iter()
        .filter(|(region, _)| {
            properties != "trPr"
                || matches!(
                    *region,
                    "wholeTable" | "band1Horz" | "band2Horz" | "firstRow" | "lastRow"
                )
        })
        .filter_map(|(region, _)| {
            let part = parts
                .iter()
                .find(|part| string(field(Some(part), "type")) == Some(region));
            boolean(field(field(part, properties), key))
        })
        .next_back()
        .or_else(|| boolean(field(field(style, properties), key)))
            == Some(true)
    }

    /// Whether the table has a style: its own, else the default table style.
    pub(crate) fn styled(&self) -> bool {
        table_style_borders(field(Some(&self.table), "formatting"), self.styles)
            .0
            .is_some()
    }

    /// The paragraph and run properties the table's style gives the text of the cell in grid
    /// columns `start_column..end_column` of row `row_index`, as seeding projects them.
    pub(crate) fn cell_text(
        &self,
        row_index: usize,
        start_column: usize,
        end_column: usize,
    ) -> (Option<Value>, Option<Value>) {
        let (style, _) = table_style_borders(field(Some(&self.table), "formatting"), self.styles);
        let formatting = |property: &str| {
            table_cell_style_formatting(
                &self.table,
                style,
                row_index,
                start_column,
                end_column,
                self.columns,
                property,
            )
        };
        (formatting("pPr"), formatting("rPr"))
    }
}

/// Style resolution for the text of a cell whose table style the seed did not write into it: what
/// an export writes for it is compared against the styles, and against the table style properties
/// its text was seeded with if any, and what reopening that export seeds resolves through the
/// cell's table style properties as well.
pub(crate) struct CellTextStyle {
    source: Arc<SourceMetadata>,
    exported: StyleResolver,
    styles: StyleResolver,
}

impl std::fmt::Debug for CellTextStyle {
    fn fmt(&self, f: &mut std::fmt::Formatter<'_>) -> std::fmt::Result {
        f.debug_struct("CellTextStyle").finish_non_exhaustive()
    }
}

impl CellTextStyle {
    pub(crate) fn new(source: Arc<SourceMetadata>) -> Self {
        let exported = source.styles.clone();
        let styles = source.styles.clone();
        Self {
            source,
            exported,
            styles,
        }
    }

    /// Resolves through the table style paragraph and run properties of one cell, whose text was
    /// seeded in `seeded_story` if it was.
    pub(crate) fn set_cell(
        &mut self,
        seeded_story: Option<&str>,
        (paragraph, run): (Option<Value>, Option<Value>),
    ) {
        let (seeded_paragraph, seeded_run) = seeded_story
            .and_then(|story| self.source.cell_table_styles(story))
            .cloned()
            .unwrap_or_default();
        self.exported
            .set_table_paragraph_formatting(seeded_paragraph);
        self.exported.set_table_run_formatting(seeded_run);
        self.styles.set_table_paragraph_formatting(paragraph);
        self.styles.set_table_run_formatting(run);
    }

    /// What an export compares a run of `run_style` in a paragraph of `paragraph_style` against.
    pub(crate) fn exported_run_inheritance(
        &self,
        paragraph_style: Option<&str>,
        run_style: Option<&str>,
    ) -> JsonObject {
        self.exported.run_attrs(paragraph_style, run_style)
    }

    /// What an export compares the properties of a paragraph of `paragraph_style` in the cell, whose
    /// text was `seeded` with another table style or not at all, against.
    pub(crate) fn exported_paragraph_inheritance(
        &self,
        paragraph_style: Option<&str>,
        seeded: bool,
    ) -> Option<Value> {
        let exported = if seeded { &self.exported } else { &self.styles };
        exported
            .resolve_paragraph_style(paragraph_style)
            .paragraph
            .clone()
    }

    /// The attributes seeding gives a run saved with `formatting` in a paragraph of
    /// `paragraph_style` in the cell.
    pub(crate) fn run_attrs(
        &self,
        paragraph_style: Option<&str>,
        formatting: Value,
    ) -> Result<Vec<(String, Any)>, String> {
        payload(seed_run_attrs(&self.styles, paragraph_style, formatting))
    }

    /// The pilcrow properties seeding gives a paragraph saved with `formatting` in the cell.
    pub(crate) fn paragraph_values(&self, formatting: Value) -> Result<Vec<(String, Any)>, String> {
        let paragraph = json!({ "type": "paragraph", "formatting": formatting, "content": [] });
        payload(para_attrs_to_ppr(paragraph_attrs(
            &paragraph,
            &self.styles,
            &[],
            &[],
            None,
        )))
    }
}

/// The paragraph properties that only space paragraphs and lines.
const SPACING_KEYS: [&str; 10] = [
    "spaceBefore",
    "spaceAfter",
    "spaceBeforeLines",
    "spaceAfterLines",
    "lineSpacing",
    "lineSpacingRule",
    "beforeAutospacing",
    "afterAutospacing",
    "spacingExplicit",
    "contextualSpacing",
];

/// The table properties a plain grid may set. The band sizes do nothing without formatting for
/// bands.
const GRID_KEYS: [&str; 5] = [
    "borders",
    "cellMargins",
    "indent",
    "styleRowBandSize",
    "styleColBandSize",
];

impl SourceMetadata {
    /// The families the font table offers for a missing one, by lowercase family.
    pub(crate) fn font_alternates(&self) -> &BTreeMap<String, Vec<String>> {
        &self.structure.font_alternates
    }

    #[cfg(feature = "pdf")]
    pub(crate) fn default_language(&self) -> Option<String> {
        let language = field(field(self.styles.doc_defaults.as_ref(), "rPr"), "language");
        ["latin", "eastAsia", "bidi"]
            .into_iter()
            .find_map(|slot| string(field(language, slot)))
            .map(str::to_owned)
    }

    /// The id of the table style called `name`: Word keeps the names of its own styles in English
    /// whatever their ids. Case does not count, nor do the aliases after a comma.
    /// Only a style that, with its parents, sets spacing for paragraphs, margins for cells and a
    /// border on all six sides, the top one drawn. Its color is not from the theme, nor both
    /// automatic and set: that is what a color over an automatic one of the parent leaves.
    pub(crate) fn table_style_named(&self, name: &str) -> Option<String> {
        let mut styles = self.styles.styles.iter();
        let (id, _) = styles.find(|(_, style)| {
            string(field(Some(style), "type")) == Some("table")
                && string(field(Some(style), "name"))
                    .and_then(|names| names.split(',').next())
                    .is_some_and(|own| own.trim().eq_ignore_ascii_case(name))
                && ["rPr", "trPr", "tcPr", "tblStylePr"]
                    .iter()
                    .all(|key| field(Some(style), key).is_none())
                && object(field(Some(style), "pPr"))
                    .is_none_or(|set| set.keys().all(|key| SPACING_KEYS.contains(&key.as_str())))
                && object(field(Some(style), "tblPr"))
                    .is_some_and(|set| set.keys().all(|key| GRID_KEYS.contains(&key.as_str())))
                && object(field(field(Some(style), "tblPr"), "borders")).is_some_and(|sides| {
                    let line = sides.get("top");
                    let color = field(line, "color");
                    let indent = field(field(Some(style), "tblPr"), "indent");
                    sides.len() == 6
                        && number(field(indent, "value")).is_none_or(|width| width == 0.0)
                        && !matches!(string(field(line, "style")), None | Some("nil" | "none"))
                        && field(color, "themeColor").is_none()
                        && (field(color, "auto").is_none() || field(color, "rgb").is_none())
                })
        })?;
        Some(id.clone())
    }

    /// The edge the table style `id` draws around every cell, wherever the cell is, if it is the
    /// same on all sides. An automatic color is black, so that the toolbar can show it.
    pub(crate) fn uniform_table_edge(&self, id: &str) -> Option<Value> {
        let formatting = json!({ "styleId": id });
        let (style, borders) = table_style_borders(Some(&formatting), &self.styles);
        let by_position = array(field(style, "tblStylePr"))
            .iter()
            .any(|part| field(field(Some(part), "tcPr"), "borders").is_some());
        let top = field(borders, "top").filter(|top| !by_position && !top.is_null())?;
        let sides = ["bottom", "left", "right", "insideH", "insideV"];
        sides
            .iter()
            .all(|side| field(borders, side) == Some(top))
            .then(|| {
                let mut edge = top.clone();
                if string(field(field(Some(top), "color"), "rgb")).is_none() {
                    edge["color"] = json!({ "rgb": "000000" });
                }
                edge
            })
    }

    /// The id of the table style called `name`, whatever its formatting.
    fn table_style_called(&self, name: &str) -> Option<String> {
        let mut styles = self.styles.styles.iter();
        let (id, _) = styles.find(|(_, style)| {
            string(field(Some(style), "type")) == Some("table")
                && string(field(Some(style), "name"))
                    .and_then(|names| names.split(',').next())
                    .is_some_and(|own| own.trim().eq_ignore_ascii_case(name))
        })?;
        Some(id.clone())
    }

    /// Style resolution for the cells of `table`, a table the seed never projected, in the parsed
    /// model shape: `formatting`, `columnWidths` and `rows` with their `formatting` and `cells`.
    pub(crate) fn unseeded_table_style(
        &self,
        mut table: Value,
        theme: Option<Value>,
    ) -> UnseededTableStyle<'_> {
        let columns = table_column_count(&table);
        let edge_columns = row_total_columns(&table);
        let style_id = string(field(field(Some(&table), "formatting"), "styleId"));
        let (styles, known) = self.table_styles(style_id);
        let known = (known != style_id).then(|| json!(known));
        if let Some(known) = known {
            table["formatting"]["styleId"] = known;
        }
        UnseededTableStyle {
            styles,
            table,
            theme,
            columns,
            edge_columns,
        }
    }

    /// Whether the table style `style_id`, else the default one, turns on `key` of its `trPr` or
    /// `tcPr` in any of its parts.
    pub(crate) fn table_style_turns_on(
        &self,
        style_id: Option<&str>,
        properties: &str,
        key: &str,
    ) -> bool {
        let style = style_id
            .and_then(|id| self.styles.style(id))
            .or_else(|| self.styles.default_style("table"));
        let on = |part: Option<&Value>| boolean(field(field(part, properties), key)) == Some(true);
        on(style)
            || array(field(style, "tblStylePr"))
                .iter()
                .any(|part| on(Some(part)))
    }

    /// Whether the source cell seeded as `story` turns `w:noWrap` off. A peer that joined a shared
    /// document does not know.
    pub(crate) fn turns_no_wrap_off(&self, story: &str) -> bool {
        self.structure.no_wrap_off.contains(story)
    }

    pub(crate) fn table_cell_margins(
        &self,
        style_id: Option<&str>,
        bidi: bool,
    ) -> [Option<f64>; 4] {
        let (styles, style_id) = self.table_styles(style_id);
        styles.table_cell_margins(style_id, bidi)
    }

    /// The `w:tblLook` of the table style `style_id`, else of the default one.
    pub(crate) fn table_style_look(&self, style_id: Option<&str>) -> Option<Value> {
        let (styles, style_id) = self.table_styles(style_id);
        let style = style_id
            .and_then(|id| styles.style(id))
            .or_else(|| styles.default_style("table"));
        field(field(style, "tblPr"), "look").cloned()
    }

    /// The styles that resolve `style_id`, and its id there: with Word's built-in table styles if
    /// only they define it. Those take their cell margins from the document's Normal Table, else
    /// have those of Word's.
    fn table_styles<'a>(&self, style_id: Option<&'a str>) -> (&StyleResolver, Option<&'a str>) {
        let Some(id) = style_id.filter(|id| self.builtin_table_style(id)) else {
            return (&self.styles, style_id);
        };
        let styles = self.builtin_styles.get_or_init(|| {
            let mut styles = self.styles.clone();
            let normal = styles
                .default_table
                .clone()
                .filter(|_| self.defines_normal_table());
            let defined = Arc::make_mut(&mut styles.styles);
            for builtin in builtin_table_styles() {
                let mut style = builtin.style.clone();
                if let Some(properties) = style.tbl_pr.as_mut().filter(|_| normal.is_some()) {
                    properties.cell_margins = None;
                }
                style.based_on = normal.clone();
                let style = serde_json::to_value(style).expect("a parsed style serializes");
                let id = builtin.style.style_id.clone();
                defined.entry(id).or_insert(style);
            }
            styles
        });
        (styles, Some(builtin_id(id)))
    }

    pub(crate) fn defines_table_style(&self, style_id: &str) -> bool {
        string(field(self.styles.style(style_id), "type")) == Some("table")
    }

    /// The id a table takes to use the style `style_id`: a table style of the document, or a
    /// built-in one, which the document may define under another id. One it does not define takes
    /// none of the ids in `missing`.
    pub(crate) fn table_style_id(
        &self,
        style_id: &str,
        missing: impl FnOnce() -> BTreeSet<String>,
    ) -> Option<String> {
        if self.defines_table_style(style_id) {
            return Some(style_id.to_owned());
        }
        if !self.styles.enabled || self.styles.style(style_id).is_some() {
            return None;
        }
        let name = builtin_name(style_id)?;
        if let Some(own) = self.table_style_called(name) {
            return Some(own);
        }
        let missing = missing();
        let id = builtin_id(style_id);
        std::iter::once(id.to_owned())
            .chain((1u32..).map(|number| format!("{id}_{number}")))
            .find(|id| self.styles.style(id).is_none() && !missing.contains(id))
    }

    /// Whether the default table style is Word's Normal Table, on which Word bases the others.
    pub(crate) fn defines_normal_table(&self) -> bool {
        string(field(self.styles.default_style("table"), "name")) == Some("Normal Table")
    }

    /// Whether only Word's built-in table styles define `style_id`.
    pub(crate) fn builtin_table_style(&self, style_id: &str) -> bool {
        self.styles.style(style_id).is_none() && builtin_name(style_id).is_some()
    }

    /// The bottom side the merged cell `story` was opened with, if its last row gives it another.
    pub(crate) fn opened_merge_bottom(&self, story: &str) -> Option<Any> {
        let line = self.structure.merged_lines.get(story)?;
        Some(match &line.borders {
            Any::Map(sides) => sides.get("bottom").cloned().unwrap_or(Any::Null),
            _ => Any::Null,
        })
    }

    /// The bottom side that its last row gives a merged cell, null for none: while the cell has the
    /// borders and its table the cells they were opened with. After that its own borders count. Its
    /// diagonals are no part of that.
    pub(crate) fn merged_line(
        &self,
        story: &str,
        borders: Option<&Any>,
        shape: impl FnOnce() -> u32,
    ) -> Option<&Any> {
        let line = self.structure.merged_lines.get(story)?;
        let borders = borders.unwrap_or(&Any::Null);
        let unchanged =
            has_sides_of(borders, &line.borders) && has_sides_of(&line.borders, borders);
        (unchanged && line.shape == shape()).then_some(&line.last)
    }

    pub(crate) fn plain_patch_style_supported(
        &self,
        story: &str,
        paragraph_style: Option<&str>,
        source: &SourceIndex,
    ) -> bool {
        let Some(styles) = self
            .patch_paragraph_styles
            .get_or_init(|| PatchParagraphStyles::from_source(source))
        else {
            return false;
        };
        let table = self.cell_table_styles(story);
        if !styles.defaults_supported
            || table.is_some_and(|(paragraph, _)| {
                object(paragraph.as_ref()).is_some_and(|properties| !properties.is_empty())
            })
        {
            return false;
        }
        let mut current = paragraph_style.or(self.styles.default_paragraph.as_deref());
        for _ in 0..64 {
            let Some(id) = current else {
                return true;
            };
            if styles.unsupported.contains(id) {
                return false;
            }
            let Some(style) = self.styles.style(id) else {
                return false;
            };
            current = string(field(Some(style), "basedOn"));
        }
        false
    }

    pub(crate) fn seed_identity(&self, story: &str) -> Option<(u32, u32)> {
        self.structure.seeded_content.get(story).copied()
    }

    pub(crate) fn body_inline_slot(
        &self,
        paragraph: &str,
        offset: u32,
        field_payload: Option<&BTreeMap<String, Any>>,
        attributes: &BTreeMap<String, Any>,
    ) -> Option<(usize, Option<usize>)> {
        let slot = self
            .structure
            .body_inline_slots
            .get(paragraph)?
            .get(&offset)?;
        (slot.field_payload.as_ref() == field_payload && slot.attributes == *attributes)
            .then_some((slot.node, slot.run_item))
    }

    /// The paragraph of the body that was opened with the inline at `offset`.
    pub(crate) fn body_inline_owner(&self, offset: u32) -> Option<&str> {
        let mut paragraphs = self.structure.body_inline_slots.iter();
        let owner = paragraphs.find(|(_, slots)| slots.contains_key(&offset));
        owner.map(|(paragraph, _)| paragraph.as_str())
    }

    pub(crate) fn changed_body_paragraph_property(
        &self,
        paragraph: &str,
        attributes: &BTreeMap<String, Any>,
    ) -> Option<&'static str> {
        let seeded = self.structure.body_paragraph_properties.get(paragraph);
        let style = match attributes.get("pStyle") {
            Some(Any::String(style)) => Some(style.as_ref()),
            _ => None,
        };
        let noted = |key: &str| matches!(attributes.get("_originalFormatting"), Some(Any::Map(own)) if own.contains_key(key));
        RETAINED_PARAGRAPH_PROPERTIES.into_iter().find(|key| {
            let live = attributes
                .get(*key)
                .filter(|value| !matches!(value, Any::Null | Any::Undefined));
            // What the style of the paragraph gives is not written.
            live != seeded.and_then(|seeded| seeded.get(*key))
                && (noted(key) || live != self.styles.given(style, key).as_ref())
        })
    }

    pub(crate) fn raw_marks_match(&self, txn: &impl ReadTxn) -> bool {
        let seeded = &self.structure.raw_marks;
        txn.get_map(crate::RAW_INLINES).map_or_else(
            || seeded.is_empty(),
            |marks| {
                marks.len(txn) as usize == seeded.len()
                    && marks.iter(txn).all(|(id, value)| {
                        matches!(value, Out::Any(value) if seeded.get(id) == Some(&value))
                    })
            },
        )
    }

    pub(crate) fn has_seed_identities(&self) -> bool {
        !self.structure.seeded_content.is_empty()
    }

    pub(crate) fn seed_identities(&self) -> BTreeMap<String, (u32, u32)> {
        self.structure
            .seeded_content
            .iter()
            .map(|(story, range)| (story.clone(), *range))
            .collect()
    }

    pub(crate) fn restore_seed_identities(
        &mut self,
        identities: BTreeMap<String, (u32, u32)>,
    ) -> Result<(), String> {
        let mut ranges = HashMap::new();
        for (story, (clock, len)) in identities {
            if len == 0 || clock.checked_add(len).is_none() {
                return Err("invalid seeded content identity".to_owned());
            }
            ranges.insert(story, (clock, len));
        }
        self.structure.seeded_content = ranges;
        Ok(())
    }

    pub(crate) fn paragraph_content_unchanged<T: ReadTxn>(
        &self,
        txn: &T,
        story: &TextRef,
        story_id: &str,
        start: u32,
        pilcrow: u32,
    ) -> bool {
        let Some(&(clock, len)) = self.structure.seeded_content.get(story_id) else {
            return false;
        };
        let BranchID::Nested(origin) = AsRef::<yrs::branch::Branch>::as_ref(story).id() else {
            return false;
        };
        if origin.clock >= clock {
            return false;
        }
        let Some(end) = clock.checked_add(len) else {
            return false;
        };
        let Some(mark) = story
            .sticky_index(txn, pilcrow, Assoc::After)
            .and_then(|index| index.id().copied())
        else {
            return false;
        };
        if mark.client != origin.client || mark.clock >= end {
            return false;
        }
        let Some(first) = pilcrow
            .checked_sub(start)
            .and_then(|len| mark.clock.checked_sub(len))
        else {
            return false;
        };
        if first < clock {
            return false;
        }
        let snapshot = txn.snapshot();
        if snapshot.state_map.get(&mark.client) < end
            || snapshot
                .delete_set
                .get(&mark.client)
                .is_some_and(|deleted| {
                    deleted
                        .ranges()
                        .any(|range| range.start <= mark.clock && first < range.end)
                })
        {
            return false;
        }
        StickyIndex::from_id(ID::new(mark.client, first), Assoc::After)
            .get_offset(txn)
            .is_some_and(|offset| {
                offset.index == start
                    && offset.branch.id() == AsRef::<yrs::branch::Branch>::as_ref(story).id()
            })
    }

    pub(crate) fn is_seeded_paragraph<T: ReadTxn>(
        &self,
        txn: &T,
        story: &TextRef,
        story_id: &str,
        pilcrow: u32,
    ) -> bool {
        let Some(&(clock, len)) = self.structure.seeded_content.get(story_id) else {
            return false;
        };
        let BranchID::Nested(origin) = AsRef::<yrs::branch::Branch>::as_ref(story).id() else {
            return false;
        };
        if origin.clock >= clock {
            return false;
        }
        let Some(end) = clock.checked_add(len) else {
            return false;
        };
        let Some(mark) = story
            .sticky_index(txn, pilcrow, Assoc::After)
            .and_then(|index| index.id().copied())
        else {
            return false;
        };
        mark.client == origin.client && mark.clock >= clock && mark.clock < end
    }

    pub(crate) fn restyle_run_boundaries(&self, story: &str, para_id: &str) -> Option<Any> {
        let runs = self
            .structure
            .restyle_runs
            .get(&(story.to_owned(), para_id.to_owned()))?;
        any_from_value(Value::Array(runs.clone())).ok()
    }

    pub(crate) fn patch_table_styles(&self) -> &PatchTableStyles {
        &self.structure.patch_table_styles
    }

    /// Whether `story` is in a cell and what the styles of the tables give was not read yet.
    pub(crate) fn lacks_table_styles(&self, story: &str) -> bool {
        !self.structure.patch_table_styles_read
            && self.peer_patch_table_styles.get().is_none()
            && std::iter::once(story)
                .chain(story.match_indices(':').map(|(at, _)| &story[..at]))
                .any(|prefix| crate::structured::source::cell_table(prefix).is_some())
    }

    pub(crate) fn prepare_patch_table_styles(&self, story: &str, source: &SourceIndex) {
        if self.lacks_table_styles(story) {
            self.peer_patch_table_styles
                .get_or_init(|| source.patch_table_styles().clone());
        }
    }

    fn cell_table_styles(&self, story: &str) -> Option<&(Option<Value>, Option<Value>)> {
        self.structure.patch_table_styles.get(story).or_else(|| {
            self.peer_patch_table_styles
                .get()
                .and_then(|styles| styles.get(story))
        })
    }

    pub(crate) fn story_styles(&self, story: &str) -> Cow<'_, StyleResolver> {
        let Some((paragraph, run)) = self.cell_table_styles(story) else {
            return Cow::Borrowed(&self.styles);
        };
        let mut styles = self.styles.clone();
        styles.set_table_paragraph_formatting(paragraph.clone());
        styles.set_table_run_formatting(run.clone());
        Cow::Owned(styles)
    }

    pub(crate) fn patch_inheritance(
        &self,
        story: &str,
        paragraph_style: Option<&str>,
        run_style: Option<&str>,
    ) -> (JsonObject, JsonObject) {
        let styles = self.story_styles(story);
        let properties = styles.paragraph_defaults(paragraph_style, None);
        let mut run = inherited_run_attrs(&styles, paragraph_style, run_style);
        let direct = run_style.map(|id| json!({ "styleId": id }));
        let effective = styles.effective_run_formatting(paragraph_style, direct.as_ref());
        for key in ["boldCs", "italicCs"] {
            if let Some(value) = field(effective.as_ref(), key).and_then(Value::as_bool) {
                run.insert(key.to_owned(), Value::Bool(value));
            }
        }
        (properties, run)
    }

    pub(crate) fn patch_has_run_revisions(&self, story: &str, key: &str) -> bool {
        self.structure
            .run_revisions
            .contains(&(story.to_owned(), key.to_owned()))
    }

    pub(crate) fn seeded_run_attrs(
        &self,
        story: &str,
        paragraph_style: Option<&str>,
        formatting: Option<&Any>,
    ) -> Result<Vec<(String, Any)>, String> {
        let formatting = formatting
            .map(serde_json::to_value)
            .transpose()
            .map_err(|error| error.to_string())?
            .unwrap_or_else(|| json!({}));
        payload(seed_run_attrs(
            &self.story_styles(story),
            paragraph_style,
            formatting,
        ))
    }

    pub(crate) fn rebuild_peer_metadata(&mut self) -> Result<(), String> {
        self.read.rebuild_peer_metadata()
    }

    pub(crate) fn has_paragraph_style(&self, style_id: &str) -> bool {
        self.styles
            .style(style_id)
            .is_some_and(|style| string(field(Some(style), "type")) == Some("paragraph"))
    }

    /// What seeding produces for an unformatted paragraph carrying only `style_id`.
    pub(crate) fn styled_paragraph(
        &self,
        style_id: Option<&str>,
    ) -> Result<StyledParagraph, String> {
        Ok(StyledParagraph {
            properties: payload(self.styles.paragraph_defaults(style_id, None))?,
            run: payload(inherited_run_attrs(&self.styles, style_id, None))?,
        })
    }

    pub(crate) fn numbered_insert_styles(
        &self,
        style_id: &str,
        source: &SourceIndex,
    ) -> Option<docx_parse::StyleMap> {
        const INHERITED: &[&str] = &[
            "afterAutospacing",
            "beforeAutospacing",
            "borders",
            "contextualSpacing",
            "hangingIndent",
            "hangingIndentChars",
            "indentFirstLine",
            "indentFirstLineChars",
            "indentLeft",
            "indentLeftChars",
            "indentRight",
            "indentRightChars",
            "keepLines",
            "keepNext",
            "lineSpacing",
            "lineSpacingRule",
            "numPr",
            "outlineLevel",
            "runProperties",
            "shading",
            "snapToGrid",
            "spaceAfter",
            "spaceAfterLines",
            "spaceBefore",
            "spaceBeforeLines",
            "spacingExplicit",
            "suppressAutoHyphens",
            "suppressLineNumbers",
            "tabs",
        ];
        let run_supported = |run| {
            object(run).is_none_or(|properties| {
                properties
                    .keys()
                    .all(|key| matches!(key.as_str(), "bold" | "italic" | "fontSize" | "language"))
            })
        };
        let supported = |style| {
            let ppr = field(style, "pPr");
            run_supported(field(style, "rPr"))
                && run_supported(field(ppr, "runProperties"))
                && array(field(ppr, "tabs")).len() <= 64
                && ppr.and_then(Value::as_object).is_none_or(|properties| {
                    properties
                        .keys()
                        .all(|key| INHERITED.contains(&key.as_str()))
                })
        };
        let defaults = self.styles.doc_defaults.as_ref();
        let raw = self
            .patch_paragraph_styles
            .get_or_init(|| PatchParagraphStyles::from_source(source))
            .as_ref()?;
        if !raw.numbered_defaults_supported
            || field(field(defaults, "pPr"), "numPr").is_some()
            || !supported(defaults)
            || !supported(self.styles.default_style("character"))
        {
            return None;
        }
        let raw_supported = |id: &str| raw.numbered_styles.get(id) == Some(&true);
        let mut current = self.styles.default_character.as_deref();
        let mut seen = HashSet::new();
        while let Some(id) = current {
            if !seen.insert(id) || !raw_supported(id) {
                return None;
            }
            current = string(field(self.styles.style(id), "basedOn"));
        }
        let mut current = Some(style_id);
        let mut chain = Vec::new();
        seen.clear();
        while let Some(id) = current {
            let style = self.styles.style(id)?;
            if id.len() > 256
                || id.chars().any(char::is_control)
                || !seen.insert(id)
                || !raw_supported(id)
                || !supported(Some(style))
            {
                return None;
            }
            chain.push((id, style));
            current = string(field(Some(style), "basedOn"));
        }
        let styles: docx_parse::StyleMap = chain
            .into_iter()
            .map(|(id, style)| {
                let p_pr = field(Some(style), "pPr")
                    .map(docx_parse::json::read_model_tree)
                    .transpose()
                    .ok()?;
                Some((
                    id.to_owned(),
                    docx_parse::Style {
                        style_id: id.to_owned(),
                        style_type: "paragraph".to_owned(),
                        based_on: string(field(Some(style), "basedOn")).map(str::to_owned),
                        p_pr,
                        ..Default::default()
                    },
                ))
            })
            .collect::<Option<_>>()?;
        let properties = styles.get(style_id)?.p_pr.as_ref()?.num_pr.as_ref()?;
        bounded_insert_numbering(&self.read.numbering, properties)?;
        Some(styles)
    }

    pub(crate) fn numbered_paragraph(
        &self,
        styles: &docx_parse::StyleMap,
        style_id: &str,
        text: &str,
        budget: &mut docx_parse::ParseBudget<'_>,
        ids: &mut docx_parse::HexIdAllocator,
    ) -> Result<Option<ParagraphRecord>, docx_parse::ParseError> {
        let xml = format!(
            r#"<w:p xmlns:w="{}"><w:pPr><w:pStyle w:val="{}"/></w:pPr><w:r><w:t xml:space="preserve">{}</w:t></w:r></w:p>"#,
            docx_parse::namespaces::W,
            escape_xml(style_id),
            escape_xml(text),
        );
        let part = &self.read.document_part;
        let xml = docx_parse::parse_xml(xml.as_bytes(), part, budget)?;
        let Some(root) = xml.root() else {
            return Ok(None);
        };
        let paragraph = docx_parse::parse_paragraph(
            root,
            None,
            None,
            Some(styles),
            None,
            Some(&self.read.numbering),
            part,
            budget,
            ids,
            None,
            false,
            0,
        )?;
        Ok((|| {
            paragraph.list_rendering.as_ref()?;
            let paragraph = serde_json::to_value(paragraph).ok()?;
            let seeded = paragraph_units(&paragraph, &self.styles, None, &BTreeMap::new());
            let num_pr = seeded.ppr.get("numPr")?;
            if field(seeded.ppr.get("_originalFormatting"), "numPrFromStyle") != Some(num_pr) {
                return None;
            }
            let [unit]: [InlineUnit; 1] = seeded.units.try_into().ok()?;
            let UnitContent::Text(content) = unit.content else {
                return None;
            };
            (content == text).then_some(ParagraphRecord {
                text: String::new(),
                runs: vec![OverlayRun {
                    text: content,
                    overlay: payload(unit.attrs).ok()?,
                }],
                properties: payload(seeded.ppr).ok()?,
                run: Vec::new(),
            })
        })())
    }

    /// The run formatting typed text takes in a paragraph of `style_id` inside a content control
    /// whose own run properties are `control` (a parsed `w:rPr`).
    pub(crate) fn control_run(
        &self,
        style_id: Option<&str>,
        control: Option<&Value>,
    ) -> Result<Vec<(String, Any)>, String> {
        let formatting = style_id.map_or_else(|| json!({}), |id| json!({ "styleId": id }));
        let paragraph = json!({ "type": "paragraph", "formatting": formatting, "content": [] });
        let style = paragraph_style_formatting(&paragraph, &self.styles, None);
        let run_style = self.styles.run_style_own(string(field(control, "styleId")));
        let inherited = merge_style_run_formatting(style.as_deref(), run_style);
        let merged = merge_text_formatting(inherited.as_ref(), control);
        payload(marks_to_attrs(&formatting_to_marks(merged.as_ref())))
    }

    /// How the save projection restores each raw XML block of `story` when only the paragraphs
    /// `alive` accepts remain.
    pub(crate) fn opaque_restorations(
        &self,
        story: &str,
        alive: impl Fn(&str) -> bool,
    ) -> Vec<Restoration> {
        let Some(blocks) = self.structure.blocks.get(story) else {
            return Vec::new();
        };
        blocks
            .iter()
            .enumerate()
            .filter(|(_, block)| matches!(block, SourceBlock::Raw))
            .map(|(index, _)| {
                let mut skipped = false;
                for block in &blocks[index + 1..] {
                    match block {
                        SourceBlock::Anchor(id) if alive(id) => {
                            return if skipped {
                                Restoration::Displaced
                            } else {
                                Restoration::Before(id.clone())
                            };
                        }
                        SourceBlock::Other => skipped = true,
                        _ => {}
                    }
                }
                Restoration::Unanchored
            })
            .collect()
    }

    pub(crate) fn recover_table_line_grid(
        &mut self,
        package: &ooxml_opc::RetainedPackage,
    ) -> Result<(), String> {
        if self
            .read
            .settings
            .as_ref()
            .and_then(|settings| settings.get("compatibilityFlags"))
            .is_some_and(|flags| flags.get("adjustLineHeightInTable").is_some())
        {
            return Ok(());
        }
        let Some(position) = package
            .parts()
            .position(|(name, _)| name.eq_ignore_ascii_case("word/settings.xml"))
        else {
            return Ok(());
        };
        let xml = package.read(position)?;
        let limits = docx_parse::ParseLimits::default();
        let settings = docx_parse::parse_settings(
            Some(&xml),
            "word/settings.xml",
            &mut docx_parse::ParseBudget::new(&limits),
        )
        .map_err(|error| error.to_string())?;
        let stored = self.read.settings.get_or_insert_with(|| json!({}));
        if let Some(stored) = stored.as_object_mut()
            && let Some(flags) = stored
                .entry("compatibilityFlags")
                .or_insert_with(|| json!({}))
                .as_object_mut()
        {
            flags
                .entry("adjustLineHeightInTable")
                .or_insert_with(|| json!(settings.compatibility_flags.adjust_line_height_in_table));
        }
        Ok(())
    }

    pub(crate) fn read(&self) -> &ReadSource {
        &self.read
    }

    pub(crate) fn projection_inheritance(&self) -> RunInheritance {
        RunInheritance(self.styles.clone())
    }

    /// The document's numbering definitions.
    pub(crate) fn numbering(&self) -> Arc<docx_parse::NumberingMap> {
        Arc::clone(&self.read.numbering)
    }

    /// Records the comment writes committed to `doc` from now on.
    pub(crate) fn watch_comments(&mut self, doc: &EditingDoc) {
        self.read.comment_writes = CommentWrites::watch(doc);
    }

    pub(crate) fn styles(&self) -> StyleResolver {
        self.styles.clone()
    }

    pub(crate) fn has_style(&self, style_id: &str) -> bool {
        self.styles.style(style_id).is_some()
    }

    /// Whether one style hides text and another turns hidden off: how the two combine in a run is
    /// in doubt.
    pub(crate) fn styles_disagree_on_hidden(&self) -> bool {
        let styles = self.styles.styles.values().chain(&self.styles.doc_defaults);
        let any = |hidden| {
            styles
                .clone()
                .any(|style| boolean(field(style.get("rPr"), "hidden")) == Some(hidden))
        };
        any(true) && any(false)
    }

    pub(crate) fn table_style_hides_text(&self, style_id: Option<&str>) -> bool {
        let hides = |style: &Value| boolean(field(style.get("rPr"), "hidden")) == Some(true);
        let mut current = style_id
            .and_then(|id| self.styles.style(id))
            .or_else(|| self.styles.default_style("table"));
        let mut seen = HashSet::new();
        while let Some(style) = current {
            if hides(style) || array(style.get("tblStylePr")).iter().any(hides) {
                return true;
            }
            current = string(style.get("basedOn"))
                .filter(|id| seen.insert(*id))
                .and_then(|id| self.styles.style(id));
        }
        false
    }

    /// The paragraph style that applies when a paragraph names none or an undefined one.
    pub(crate) fn default_paragraph_style(&self) -> Option<&str> {
        self.styles.default_paragraph.as_deref()
    }

    /// Numbering inherited from the paragraph style.
    pub(crate) fn style_numbering(&self, style_id: Option<&str>) -> Option<Any> {
        let style = style_id
            .and_then(|id| self.styles.style(id))
            .or_else(|| self.styles.default_style("paragraph"));
        field(field(style, "pPr"), "numPr")
            .or_else(|| field(field(self.styles.doc_defaults.as_ref(), "pPr"), "numPr"))
            .cloned()
            .and_then(|value| any_from_value(value).ok())
    }

    /// The outline level `style_id` defines, its `basedOn` chain included.
    pub(crate) fn style_outline_level(&self, style_id: &str) -> Option<f64> {
        number(field(
            field(self.styles.style(style_id), "pPr"),
            "outlineLevel",
        ))
    }

    pub(crate) fn result_run_attrs(
        &self,
        style: Option<&str>,
        run: &Value,
        text: &str,
    ) -> Option<Attrs> {
        if !cached_run_texts(run).flat_map(str::bytes).eq(text.bytes()) {
            return None;
        }
        let formatting = self
            .styles
            .effective_run_formatting(style, run.get("formatting"));
        let mut attrs = Attrs::new();
        for (key, attr) in [
            ("fontFamily", "fontFamily"),
            ("cs", "complexScript"),
            ("rtl", "rtl"),
            ("hidden", "hidden"),
        ] {
            if let Some(value) = field(formatting.as_ref(), key) {
                let mut value = value.clone();
                // Seeding a run drops the hint as well.
                if let Some(fonts) = value.as_object_mut() {
                    fonts.remove("hint");
                }
                attrs.insert(attr.into(), any_from_value(value).ok()?);
            }
        }
        Some(attrs)
    }

    /// Whether paragraph styles `left` and `right` give runs the same bold, italic, underline,
    /// strike, vertical alignment and hidden state.
    pub(crate) fn same_run_marks(&self, left: Option<&str>, right: Option<&str>) -> bool {
        let marks = |style_id: Option<&str>| {
            let style = self.styles.resolve_paragraph_style(style_id);
            [
                "bold",
                "italic",
                "underline",
                "strike",
                "vertAlign",
                "hidden",
            ]
            .map(|key| {
                field(style.run.as_deref(), key)
                    .cloned()
                    .unwrap_or(Value::Null)
            })
        };
        marks(left) == marks(right)
    }

    /// The outline level of the document's default paragraph properties.
    pub(crate) fn default_outline_level(&self) -> Option<f64> {
        number(field(
            field(self.styles.doc_defaults.as_ref(), "pPr"),
            "outlineLevel",
        ))
    }

    pub(crate) fn run_revision(&self, story: &str, para_id: &str) -> bool {
        if self.structure.run_revisions.is_empty() {
            return false;
        }
        self.structure
            .run_revisions
            .contains(&(story.to_owned(), para_id.to_owned()))
    }

    /// The stories holding a paragraph whose source runs carry tracked formatting changes.
    pub(crate) fn run_revision_stories(&self) -> impl Iterator<Item = &str> {
        self.structure
            .run_revisions
            .iter()
            .map(|(story, _)| story.as_str())
    }
}

fn has_run_property_changes(value: &Value) -> bool {
    match value {
        Value::Object(object) => {
            (string(object.get("type")) == Some("run")
                && !array(object.get("propertyChanges")).is_empty())
                || object.values().any(has_run_property_changes)
        }
        Value::Array(values) => values.iter().any(has_run_property_changes),
        _ => false,
    }
}

fn compatibility_mode_from_package(package: Option<&Value>) -> u8 {
    field(field(package, "settings"), "compatibilityFlags")
        .and_then(|flags| field(Some(flags), "compatibilityMode"))
        .and_then(|value| value.as_f64())
        .filter(|value| value.is_finite() && (0.0..=255.0).contains(value))
        .map(|value| value as u8)
        .unwrap_or(12)
}

#[derive(Clone)]
enum OrderedValue {
    Null,
    Bool(bool),
    Number(serde_json::Number),
    String(String),
    Array(Vec<OrderedValue>),
    Object(Vec<(String, OrderedValue)>),
}

impl From<Value> for OrderedValue {
    fn from(value: Value) -> Self {
        match value {
            Value::Null => Self::Null,
            Value::Bool(value) => Self::Bool(value),
            Value::Number(value) => Self::Number(value),
            Value::String(value) => Self::String(value),
            Value::Array(values) => Self::Array(values.into_iter().map(Self::from).collect()),
            Value::Object(values) => Self::Object(
                values
                    .into_iter()
                    .map(|(key, value)| (key, Self::from(value)))
                    .collect(),
            ),
        }
    }
}

struct OrderedValueVisitor;

impl<'de> Visitor<'de> for OrderedValueVisitor {
    type Value = OrderedValue;

    fn expecting(&self, formatter: &mut fmt::Formatter<'_>) -> fmt::Result {
        formatter.write_str("a JSON value")
    }

    fn visit_unit<E>(self) -> Result<Self::Value, E> {
        Ok(OrderedValue::Null)
    }

    fn visit_none<E>(self) -> Result<Self::Value, E> {
        Ok(OrderedValue::Null)
    }

    fn visit_bool<E>(self, value: bool) -> Result<Self::Value, E> {
        Ok(OrderedValue::Bool(value))
    }

    fn visit_i64<E>(self, value: i64) -> Result<Self::Value, E> {
        Ok(OrderedValue::Number(value.into()))
    }

    fn visit_u64<E>(self, value: u64) -> Result<Self::Value, E> {
        Ok(OrderedValue::Number(value.into()))
    }

    fn visit_f64<E>(self, value: f64) -> Result<Self::Value, E>
    where
        E: serde::de::Error,
    {
        serde_json::Number::from_f64(value)
            .map(OrderedValue::Number)
            .ok_or_else(|| E::custom("non-finite JSON number"))
    }

    fn visit_str<E>(self, value: &str) -> Result<Self::Value, E> {
        Ok(OrderedValue::String(value.to_owned()))
    }

    fn visit_string<E>(self, value: String) -> Result<Self::Value, E> {
        Ok(OrderedValue::String(value))
    }

    fn visit_seq<A>(self, mut sequence: A) -> Result<Self::Value, A::Error>
    where
        A: SeqAccess<'de>,
    {
        let mut values = Vec::new();
        while let Some(value) = sequence.next_element()? {
            values.push(value);
        }
        Ok(OrderedValue::Array(values))
    }

    fn visit_map<A>(self, mut object: A) -> Result<Self::Value, A::Error>
    where
        A: MapAccess<'de>,
    {
        let mut entries = Vec::new();
        while let Some(entry) = object.next_entry::<String, OrderedValue>()? {
            if entry.0 != SOURCE_ORDINAL {
                entries.push(entry);
            }
        }
        Ok(OrderedValue::Object(entries))
    }
}

impl<'de> Deserialize<'de> for OrderedValue {
    fn deserialize<D>(deserializer: D) -> Result<Self, D::Error>
    where
        D: serde::Deserializer<'de>,
    {
        deserializer.deserialize_any(OrderedValueVisitor)
    }
}

#[derive(Clone, Default, Serialize, Deserialize)]
#[serde(deny_unknown_fields)]
pub struct StyleResolver {
    enabled: bool,
    styles: Arc<BTreeMap<String, Value>>,
    #[serde(deserialize_with = "crate::peer_bootstrap::required_option")]
    doc_defaults: Option<Value>,
    #[serde(deserialize_with = "crate::peer_bootstrap::required_option")]
    default_paragraph: Option<String>,
    #[serde(deserialize_with = "crate::peer_bootstrap::required_option")]
    default_table: Option<String>,
    #[serde(deserialize_with = "crate::peer_bootstrap::required_option")]
    default_character: Option<String>,
    #[serde(deserialize_with = "crate::peer_bootstrap::required_option")]
    table_paragraph_formatting: Option<Value>,
    #[serde(default, skip_serializing_if = "Option::is_none")]
    table_run_formatting: Option<Value>,
    #[serde(skip)]
    memo: StyleMemo,
}

struct ResolvedParagraphStyle {
    paragraph: Option<Value>,
    run: Option<Arc<Value>>,
    default_run: Option<Arc<Value>>,
}

/// Maximum approximate retained value size across both style memos.
const STYLE_MEMO_BYTES: usize = 4 << 20;

/// Approximate fixed cost charged for every memo entry.
const STYLE_MEMO_ENTRY_BYTES: usize = 64;

/// Paragraph styles grouped by exact lookup result.
#[derive(Default)]
struct ParagraphStyleMemo {
    absent: Option<Arc<ResolvedParagraphStyle>>,
    undefined: Option<Arc<ResolvedParagraphStyle>>,
    styles: HashMap<String, Arc<ResolvedParagraphStyle>>,
}

/// Run styles grouped by exact lookup result.
#[derive(Default)]
struct RunStyleMemo {
    unstyled: Option<Option<Arc<Value>>>,
    styles: HashMap<String, Option<Arc<Value>>>,
}

/// Style memos sharing one retained value budget.
#[derive(Default)]
struct MemoState {
    paragraphs: ParagraphStyleMemo,
    runs: RunStyleMemo,
    bytes: usize,
}

#[derive(Default)]
struct StyleMemo {
    state: Mutex<MemoState>,
}

impl Clone for StyleMemo {
    fn clone(&self) -> Self {
        Self::default()
    }
}

/// Estimates JSON storage from nodes, strings, and object keys.
fn approx_bytes(value: &Value) -> usize {
    32 + match value {
        Value::String(value) => value.len(),
        Value::Array(values) => values.iter().map(approx_bytes).sum(),
        Value::Object(values) => values
            .iter()
            .map(|(key, value)| key.len() + approx_bytes(value))
            .sum(),
        _ => 0,
    }
}

fn object(value: Option<&Value>) -> Option<&Map<String, Value>> {
    value?.as_object()
}

fn array(value: Option<&Value>) -> &[Value] {
    value
        .and_then(Value::as_array)
        .map(Vec::as_slice)
        .unwrap_or(&[])
}

fn identical_json(left: &Value, right: &Value) -> bool {
    match (left, right) {
        (Value::Number(left), Value::Number(right)) => {
            left == right && left.as_f64().map(f64::to_bits) == right.as_f64().map(f64::to_bits)
        }
        (Value::Array(left), Value::Array(right)) => {
            left.len() == right.len()
                && left
                    .iter()
                    .zip(right)
                    .all(|(left, right)| identical_json(left, right))
        }
        (Value::Object(left), Value::Object(right)) => {
            left.len() == right.len()
                && left
                    .iter()
                    .zip(right)
                    .all(|((left_key, left), (right_key, right))| {
                        left_key == right_key && identical_json(left, right)
                    })
        }
        _ => left == right,
    }
}

fn field<'a>(value: Option<&'a Value>, key: &str) -> Option<&'a Value> {
    object(value)?.get(key)
}

fn string(value: Option<&Value>) -> Option<&str> {
    value?.as_str()
}

fn number(value: Option<&Value>) -> Option<f64> {
    value?.as_f64()
}

fn boolean(value: Option<&Value>) -> Option<bool> {
    value?.as_bool()
}

fn truthy(value: Option<&Value>) -> bool {
    match value {
        None | Some(Value::Null) => false,
        Some(Value::Bool(value)) => *value,
        Some(Value::Number(value)) => value.as_f64().is_some_and(|value| value != 0.0),
        Some(Value::String(value)) => !value.is_empty(),
        Some(Value::Array(_) | Value::Object(_)) => true,
    }
}

fn nullish(value: Option<&Value>) -> Value {
    value.cloned().unwrap_or(Value::Null)
}

fn js_string(value: &Value) -> String {
    match value {
        Value::String(value) => value.clone(),
        Value::Number(value) => {
            if let Some(number) = value.as_f64()
                && number.fract() == 0.0
                && number.abs() <= 9_007_199_254_740_991.0
            {
                return format!("{number:.0}");
            }
            value.to_string()
        }
        Value::Bool(value) => value.to_string(),
        Value::Null => "null".to_owned(),
        _ => serde_json::to_string(value).unwrap_or_default(),
    }
}

fn utf16_len(value: &str) -> u32 {
    value.encode_utf16().count() as u32
}

/// Aggregate xml-byte cap for opaque drawing payloads seeded into yrs state.
pub const OPAQUE_SEED_BUDGET_BYTES: u64 = 8 * 1024 * 1024;

pub fn opaque_seed_budget_exceeded(total: u64) -> String {
    format!(
        "opaque drawing seed budget exceeded ({} bytes of opaque xml, budget {} bytes)",
        total, OPAQUE_SEED_BUDGET_BYTES
    )
}

pub fn is_opaque_seed_budget_error(message: &str) -> bool {
    message.starts_with("opaque drawing seed budget exceeded")
}

fn opaque_xml_bytes(value: &Value) -> u64 {
    match value {
        Value::Array(items) => items.iter().map(opaque_xml_bytes).sum(),
        Value::Object(map) => {
            let own = match map.get("type").and_then(Value::as_str) {
                Some("opaqueDrawing") => map
                    .get("xml")
                    .and_then(Value::as_str)
                    .map_or(0, |xml| xml.len() as u64),
                _ => 0,
            };
            own + map.values().map(opaque_xml_bytes).sum::<u64>()
        }
        _ => 0,
    }
}

fn ordered_object(
    entries: impl IntoIterator<Item = (impl Into<String>, Value)>,
) -> Vec<(String, Value)> {
    entries
        .into_iter()
        .map(|(key, value)| (key.into(), value))
        .collect()
}

fn ordered_json(entries: &[(String, Value)]) -> String {
    let mut output = String::from("{");
    for (index, (key, value)) in entries.iter().enumerate() {
        if index > 0 {
            output.push(',');
        }
        output.push_str(&serde_json::to_string(key).unwrap());
        output.push(':');
        js_json_into(value, &mut output);
    }
    output.push('}');
    output
}

fn js_json(value: &Value) -> String {
    let mut out = String::new();
    js_json_into(value, &mut out);
    out
}

/// Appends JSON with JavaScript number formatting, without source ordinals.
fn js_json_into(value: &Value, out: &mut String) {
    match value {
        Value::Null => out.push_str("null"),
        Value::Bool(value) => out.push_str(&value.to_string()),
        Value::Number(value) => {
            let value = value.as_f64().unwrap_or_default();
            if value == 0.0 {
                out.push('0');
            } else {
                out.push_str(ryu_js::Buffer::new().format(value));
            }
        }
        Value::String(value) => out.push_str(&serde_json::to_string(value).unwrap()),
        Value::Array(values) => {
            out.push('[');
            for (index, value) in values.iter().enumerate() {
                if index > 0 {
                    out.push(',');
                }
                js_json_into(value, out);
            }
            out.push(']');
        }
        Value::Object(values) => {
            out.push('{');
            let values = values.iter().filter(|(key, _)| *key != SOURCE_ORDINAL);
            for (index, (key, value)) in values.enumerate() {
                if index > 0 {
                    out.push(',');
                }
                out.push_str(&serde_json::to_string(key).unwrap());
                out.push(':');
                js_json_into(value, out);
            }
            out.push('}');
        }
    }
}

impl OrderedValue {
    fn value(&self) -> Value {
        match self {
            Self::Null => Value::Null,
            Self::Bool(value) => Value::Bool(*value),
            Self::Number(value) => Value::Number(value.clone()),
            Self::String(value) => Value::String(value.clone()),
            Self::Array(values) => Value::Array(values.iter().map(Self::value).collect()),
            Self::Object(entries) => Value::Object(
                entries
                    .iter()
                    .map(|(key, value)| (key.clone(), value.value()))
                    .collect(),
            ),
        }
    }

    fn js_json(&self) -> String {
        let mut out = String::new();
        self.js_json_into(&mut out);
        out
    }

    /// Appends JSON in source order with JavaScript number formatting.
    fn js_json_into(&self, out: &mut String) {
        match self {
            Self::Null => out.push_str("null"),
            Self::Bool(value) => out.push_str(&value.to_string()),
            Self::Number(value) => {
                let value = value.as_f64().unwrap_or_default();
                if value == 0.0 {
                    out.push('0');
                } else {
                    out.push_str(ryu_js::Buffer::new().format(value));
                }
            }
            Self::String(value) => out.push_str(&serde_json::to_string(value).unwrap()),
            Self::Array(values) => {
                out.push('[');
                for (index, value) in values.iter().enumerate() {
                    if index > 0 {
                        out.push(',');
                    }
                    value.js_json_into(out);
                }
                out.push(']');
            }
            Self::Object(entries) => {
                out.push('{');
                for (index, (key, value)) in entries.iter().enumerate() {
                    if index > 0 {
                        out.push(',');
                    }
                    out.push_str(&serde_json::to_string(key).unwrap());
                    out.push(':');
                    value.js_json_into(out);
                }
                out.push('}');
            }
        }
    }

    fn is_empty(&self) -> bool {
        match self {
            Self::Array(values) => values.is_empty(),
            Self::Object(entries) => entries.is_empty(),
            _ => false,
        }
    }

    /// Whether this is a tracked cell change without formatting, which parsing never yields.
    fn is_empty_cell_change(&self) -> bool {
        let Self::Object(entries) = self else {
            return false;
        };
        entries.iter().any(|(key, value)| {
            key == "type"
                && matches!(value, Self::String(name) if name == "tableCellPropertyChange")
        }) && !entries
            .iter()
            .any(|(key, _)| matches!(key.as_str(), "previousFormatting" | "currentFormatting"))
    }

    /// Leaves each `noWrap` out that is off, and the formatting and changes that held nothing else.
    fn drop_no_wrap_off(&mut self) {
        match self {
            Self::Array(values) => {
                values.iter_mut().for_each(Self::drop_no_wrap_off);
                values.retain(|value| !value.is_empty_cell_change());
            }
            Self::Object(entries) => entries.retain_mut(|(key, value)| {
                if key == "noWrap" && matches!(value, Self::Bool(false)) {
                    return false;
                }
                let was_empty = value.is_empty();
                value.drop_no_wrap_off();
                was_empty || !value.is_empty()
            }),
            _ => {}
        }
    }

    /// The JSON as every version stores it: without a `noWrap` that is off.
    fn stored_json(&self) -> String {
        let json = self.js_json();
        if !json.contains(r#""noWrap":false"#) {
            return json;
        }
        let mut stored = self.clone();
        stored.drop_no_wrap_off();
        stored.js_json()
    }

    fn insert_source_json(&self, output: &mut BTreeMap<String, String>) {
        output
            .entry(serde_json::to_string(&self.value()).unwrap())
            .or_insert_with(|| self.stored_json());
    }

    fn collect_source_json(&self, output: &mut BTreeMap<String, String>) {
        match self {
            Self::Array(values) => {
                for value in values {
                    value.collect_source_json(output);
                }
            }
            Self::Object(entries) => {
                let node_type = entries.iter().find_map(|(key, value)| {
                    (key == "type")
                        .then_some(value)
                        .and_then(|value| match value {
                            Self::String(value) => Some(value.as_str()),
                            _ => None,
                        })
                });
                if matches!(
                    node_type,
                    Some("simpleField" | "complexField" | "shape" | "chart")
                ) {
                    self.insert_source_json(output);
                }
                if matches!(node_type, Some("inlineSdt" | "blockSdt"))
                    && let Some((_, properties)) =
                        entries.iter().find(|(key, _)| key == "properties")
                {
                    properties.insert_source_json(output);
                    if let Self::Object(properties) = properties {
                        for (_, value) in properties
                            .iter()
                            .filter(|(key, _)| matches!(key.as_str(), "listItems" | "dataBinding"))
                        {
                            value.insert_source_json(output);
                        }
                    }
                }
                for (_, value) in entries {
                    value.collect_source_json(output);
                }
            }
            _ => {}
        }
    }
}

fn needs_source_json(value: &Value) -> bool {
    match value {
        Value::Array(values) => values.iter().any(needs_source_json),
        Value::Object(values) => {
            matches!(
                string(values.get("type")),
                Some("simpleField" | "complexField" | "shape" | "chart" | "inlineSdt" | "blockSdt")
            ) || values.values().any(needs_source_json)
        }
        _ => false,
    }
}

fn source_json(value: &Value, values: &BTreeMap<String, String>) -> String {
    let mut value = value.clone();
    strip_source_ordinals(&mut value);
    serde_json::to_string(&value)
        .ok()
        .and_then(|key| values.get(&key).cloned())
        .unwrap_or_else(|| OrderedValue::from(value).stored_json())
}

fn strip_source_ordinals(value: &mut Value) {
    match value {
        Value::Array(values) => values.iter_mut().for_each(strip_source_ordinals),
        Value::Object(values) => {
            values.remove(SOURCE_ORDINAL);
            values.values_mut().for_each(strip_source_ordinals);
        }
        _ => {}
    }
}

/// Removes object nulls recursively while retaining array nulls.
fn drop_nulls_in_place(value: &mut Value) {
    match value {
        Value::Array(values) => values.iter_mut().for_each(drop_nulls_in_place),
        Value::Object(values) => {
            values.retain(|_, value| !value.is_null());
            values.values_mut().for_each(drop_nulls_in_place);
        }
        _ => {}
    }
}

fn drop_nulls(mut value: Value) -> Value {
    drop_nulls_in_place(&mut value);
    value
}

fn map_from_value(value: Value) -> JsonObject {
    match value {
        Value::Object(values) => values
            .into_iter()
            .filter(|(_, value)| !value.is_null())
            .map(|(key, mut value)| {
                drop_nulls_in_place(&mut value);
                (key, value)
            })
            .collect(),
        _ => JsonObject::new(),
    }
}

fn value_from_map(value: &JsonObject) -> Value {
    Value::Object(
        value
            .iter()
            .map(|(key, value)| (key.clone(), value.clone()))
            .collect(),
    )
}

pub(crate) fn any_from_value(value: Value) -> Result<Any, String> {
    match value {
        Value::Null => Ok(Any::Null),
        Value::Bool(value) => Ok(Any::Bool(value)),
        Value::Number(value) if value.is_i64() => Ok(Any::from(value.as_i64().unwrap())),
        Value::Number(value) if value.is_u64() => Any::try_from(value.as_u64().unwrap())
            .map_err(|value| format!("JSON number {value} exceeds the yrs integer range")),
        Value::Number(value) => Ok(Any::Number(
            value
                .as_f64()
                .ok_or_else(|| format!("invalid JSON number {value}"))?,
        )),
        Value::String(value) => Ok(Any::String(Arc::from(value))),
        Value::Array(values) => values
            .into_iter()
            .map(any_from_value)
            .collect::<Result<Vec<_>, _>>()
            .map(Arc::from)
            .map(Any::Array),
        Value::Object(values) => {
            let mut entries = values
                .into_iter()
                .map(|(key, value)| Ok((key, any_from_value(value)?)))
                .collect::<Result<Vec<_>, String>>()?;
            entries.sort_unstable_by(|left, right| left.0.cmp(&right.0));
            Ok(Any::Map(Arc::new(entries.into_iter().collect())))
        }
    }
}

/// One seed's attribute and embed keys and values, so equal ones share an allocation.
#[derive(Default)]
pub(crate) struct SeedAttrs {
    strings: HashSet<Arc<str>>,
    composites: HashMap<String, Any>,
    #[cfg(test)]
    unshared: bool,
}

#[cfg(test)]
thread_local! {
    static UNSHARED_SEED_ATTRS: std::cell::Cell<bool> = const { std::cell::Cell::new(false) };
}

impl SeedAttrs {
    #[cfg(not(test))]
    pub(crate) fn for_seed() -> Self {
        Self::default()
    }

    #[cfg(test)]
    pub(crate) fn for_seed() -> Self {
        Self {
            unshared: UNSHARED_SEED_ATTRS.with(std::cell::Cell::get),
            ..Self::default()
        }
    }

    #[cfg(not(test))]
    fn unshared(&self) -> bool {
        false
    }

    #[cfg(test)]
    fn unshared(&self) -> bool {
        self.unshared
    }

    pub(crate) fn text(&mut self, value: String) -> Arc<str> {
        if self.unshared() {
            return Arc::from(value);
        }
        if let Some(shared) = self.strings.get(value.as_str()) {
            return Arc::clone(shared);
        }
        let shared = Arc::<str>::from(value);
        self.strings.insert(Arc::clone(&shared));
        shared
    }

    fn value(&mut self, value: Value) -> Result<Any, String> {
        if self.unshared() {
            return any_from_value(value);
        }
        match value {
            Value::String(value) => Ok(Any::String(self.text(value))),
            Value::Array(_) | Value::Object(_) => {
                // JSON text keeps 1, 1.0, -0.0, "1" and true apart.
                let text = value.to_string();
                if let Some(shared) = self.composites.get(&text) {
                    return Ok(shared.clone());
                }
                let shared = any_from_value(value)?;
                self.composites.insert(text, shared.clone());
                Ok(shared)
            }
            value => any_from_value(value),
        }
    }

    fn attrs(&mut self, values: JsonObject) -> Result<Attrs, String> {
        let mut entries = values
            .into_iter()
            .map(|(key, value)| Ok((self.text(key), self.value(value)?)))
            .collect::<Result<Vec<_>, String>>()?;
        entries.sort_unstable_by(|left, right| left.0.cmp(&right.0));
        Ok(entries.into_iter().collect())
    }

    /// An embed's payload; its keys are shared when the embed is written.
    fn payload(&mut self, values: JsonObject) -> Result<Vec<(String, Any)>, String> {
        values
            .into_iter()
            .map(|(key, value)| Ok((key, self.value(value)?)))
            .collect()
    }
}

pub(crate) fn payload(values: JsonObject) -> Result<Vec<(String, Any)>, String> {
    values
        .into_iter()
        .map(|(key, value)| Ok((key, any_from_value(value)?)))
        .collect()
}

fn merge_plain(target: Option<&Value>, source: Option<&Value>) -> Option<Value> {
    match (object(target), object(source)) {
        (None, None) => None,
        (Some(target), None) => Some(Value::Object(target.clone())),
        (None, Some(source)) => Some(Value::Object(source.clone())),
        (Some(target), Some(source)) => {
            let mut result = target.clone();
            for (key, value) in source {
                result.insert(key.clone(), value.clone());
            }
            Some(Value::Object(result))
        }
    }
}

fn merge_font_family(target: Option<&Value>, source: &Value) -> Value {
    let mut result = object(target).cloned().unwrap_or_default();
    let source = source.as_object().cloned().unwrap_or_default();
    for (explicit, theme) in [
        ("ascii", "asciiTheme"),
        ("hAnsi", "hAnsiTheme"),
        ("eastAsia", "eastAsiaTheme"),
        ("cs", "csTheme"),
    ] {
        if source.contains_key(explicit) || source.contains_key(theme) {
            result.remove(explicit);
            result.remove(theme);
            if let Some(value) = source.get(explicit) {
                result.insert(explicit.to_owned(), value.clone());
            }
            if let Some(value) = source.get(theme) {
                result.insert(theme.to_owned(), value.clone());
            }
        }
    }
    for (key, value) in source {
        if ![
            "ascii",
            "asciiTheme",
            "hAnsi",
            "hAnsiTheme",
            "eastAsia",
            "eastAsiaTheme",
            "cs",
            "csTheme",
        ]
        .contains(&key.as_str())
        {
            result.insert(key, value);
        }
    }
    Value::Object(result)
}

fn merge_text_formatting(target: Option<&Value>, source: Option<&Value>) -> Option<Value> {
    if object(source).is_none() {
        return target.cloned();
    }
    if object(target).is_none() {
        return source.cloned();
    }
    merge_text_formatting_owned(target.cloned(), source)
}

fn merge_text_formatting_owned(target: Option<Value>, source: Option<&Value>) -> Option<Value> {
    let Some(source_object) = object(source) else {
        return target;
    };
    let Some(Value::Object(mut result)) = target else {
        return source.cloned();
    };
    for (key, value) in source_object {
        if key == "fontFamily" && value.is_object() {
            result.insert(key.clone(), merge_font_family(result.get(key), value));
        } else if key == "color" && value.is_object() {
            let explicit = truthy(field(Some(value), "rgb"))
                || truthy(field(Some(value), "themeColor"))
                || truthy(field(Some(value), "themeTint"))
                || truthy(field(Some(value), "themeShade"));
            if !truthy(field(Some(value), "auto")) || explicit {
                result.insert(key.clone(), value.clone());
            }
        } else if value.is_object() {
            result.insert(
                key.clone(),
                merge_plain(result.get(key), Some(value)).unwrap(),
            );
        } else {
            result.insert(key.clone(), value.clone());
        }
    }
    Some(Value::Object(result))
}

fn merge_style_run_formatting(target: Option<&Value>, source: Option<&Value>) -> Option<Value> {
    let mut result = merge_text_formatting(target, source)?;
    for key in [
        "bold",
        "boldCs",
        "italic",
        "italicCs",
        "allCaps",
        "smallCaps",
        "strike",
        "doubleStrike",
        "outline",
        "shadow",
        "emboss",
        "imprint",
        "hidden",
    ] {
        if let Some(value) = field(source, key).and_then(Value::as_bool) {
            result.as_object_mut()?.insert(
                key.to_owned(),
                Value::Bool(truthy(field(target, key)) ^ value),
            );
        }
    }
    Some(result)
}

fn merge_paragraph_formatting(target: Option<&Value>, source: Option<&Value>) -> Option<Value> {
    let Some(source) = object(source) else {
        return target.cloned();
    };
    let mut result = object(target).cloned().unwrap_or_default();
    if let Some(value) = source
        .get("indentFirstLine")
        .filter(|value| !value.is_null())
    {
        result.insert("indentFirstLine".to_owned(), value.clone());
        match source.get("hangingIndent").filter(|value| !value.is_null()) {
            Some(hanging) => {
                result.insert("hangingIndent".to_owned(), hanging.clone());
            }
            None => {
                result.remove("hangingIndent");
            }
        }
    }
    for (key, value) in source {
        if key == "runProperties" {
            if let Some(merged) = merge_text_formatting(result.get(key), Some(value)) {
                result.insert(key.clone(), merged);
            }
        } else if ["borders", "numPr", "frame"].contains(&key.as_str()) {
            result.insert(
                key.clone(),
                merge_plain(result.get(key), Some(value)).unwrap_or_else(|| value.clone()),
            );
        } else if matches!(key.as_str(), "indentFirstLine" | "hangingIndent") {
            continue;
        } else {
            result.insert(key.clone(), value.clone());
        }
    }
    Some(Value::Object(result))
}

pub(crate) fn package_styles(
    parts: &[(String, Vec<u8>)],
) -> Result<(docx_parse::Theme, Option<Value>), String> {
    let part = |name: &str| {
        parts
            .iter()
            .find(|(path, _)| path == name)
            .map(|(_, bytes)| bytes.as_slice())
    };
    let limits = docx_parse::ParseLimits::default();
    let mut budget = docx_parse::ParseBudget::new(&limits);
    let failed = |error: docx_parse::ParseError| error.to_string();
    let settings =
        docx_parse::parse_settings(part("word/settings.xml"), "word/settings.xml", &mut budget)
            .map_err(failed)?;
    let mut theme = docx_parse::parse_theme(
        part("word/theme/theme1.xml"),
        "word/theme/theme1.xml",
        &mut budget,
    )
    .map_err(failed)?;
    docx_parse::apply_theme_font_lang(&mut theme, settings.theme_font_lang.as_ref());
    let definitions = part("word/styles.xml")
        .filter(|xml| !xml.is_empty())
        .map(|xml| {
            docx_parse::parse_style_definitions(xml, Some(&theme), "word/styles.xml", &mut budget)
        })
        .transpose()
        .map_err(failed)?
        .or_else(|| docx_parse::s9::absent_styles_defaults(parts, None, &limits))
        .map(serde_json::to_value)
        .transpose()
        .map_err(|error| error.to_string())?;
    Ok((theme, definitions))
}

impl StyleResolver {
    /// Cell margins in twips, `[top, right, bottom, left]`, that the document's
    /// table styles give a table naming `style_id`: that style's
    /// `w:tblCellMar`, else the default table style's, as seeding resolves them.
    pub(crate) fn table_cell_margins(
        &self,
        style_id: Option<&str>,
        bidi: bool,
    ) -> [Option<f64>; 4] {
        let default_style = self.default_style("table");
        let table_style = style_id
            .filter(|id| !id.is_empty())
            .and_then(|id| self.style(id))
            .or(default_style);
        let margins = field(field(table_style, "tblPr"), "cellMargins")
            .filter(|margins| !margins.is_null())
            .or_else(|| field(field(default_style, "tblPr"), "cellMargins"));
        cell_margin_sides(margins, bidi)
    }

    pub(crate) fn render_paragraph(&self, paragraph: &Value) -> (JsonObject, Option<Arc<Value>>) {
        (
            paragraph_attrs(paragraph, self, &[], &[], None),
            paragraph_style_formatting(paragraph, self, None),
        )
    }

    pub(crate) fn render_shape_run_attrs(
        &self,
        run: &Value,
        paragraph_formatting: Option<&Value>,
    ) -> JsonObject {
        let direct = field(Some(run), "formatting");
        let character = self.run_style_own(string(field(direct, "styleId")));
        let merged = self.run_formatting(paragraph_formatting, direct);
        let mut attrs = marks_to_attrs(&run_marks_from_formatting(
            run,
            paragraph_formatting,
            self,
            merged.as_ref(),
        ));
        for key in ["boldCs", "italicCs"] {
            if let Some(value) = field(merged.as_ref(), key).and_then(Value::as_bool) {
                attrs.insert(key.to_owned(), Value::Bool(value));
            }
        }
        if let Some(value) = field(merged.as_ref(), "cs").and_then(Value::as_bool) {
            attrs.insert("complexScript".to_owned(), Value::Bool(value));
        }
        if let Some(hint) = field(field(merged.as_ref(), "fontFamily"), "hint")
            && let Some(fonts) = attrs.get_mut("fontFamily").and_then(Value::as_object_mut)
        {
            fonts.insert("hint".to_owned(), hint.clone());
        }
        if let Some(language) = field(merged.as_ref(), "language").and_then(Value::as_object) {
            let own_language: serde_json::Map<String, Value> = language
                .iter()
                .filter(|(slot, _)| {
                    field(field(direct, "language"), slot).is_some()
                        || field(field(character, "language"), slot).is_some()
                })
                .map(|(slot, value)| (slot.clone(), value.clone()))
                .collect();
            if !own_language.is_empty() {
                attrs.insert("language".to_owned(), Value::Object(own_language));
            }
        }
        attrs
    }

    /// Reads paragraph and character inheritance from package parts.
    pub fn from_parts(parts: &[(String, Vec<u8>)]) -> Result<Self, String> {
        let (_, definitions) = package_styles(parts)?;
        Ok(Self::new(definitions.as_ref()))
    }

    pub(crate) fn run_attrs(
        &self,
        paragraph_style: Option<&str>,
        run_style: Option<&str>,
    ) -> JsonObject {
        let mut attrs = inherited_run_attrs(self, paragraph_style, run_style);
        let direct = run_style.map(|id| json!({ "styleId": id }));
        let resolved = self.effective_run_formatting(paragraph_style, direct.as_ref());
        for key in ["boldCs", "italicCs"] {
            if let Some(value) = field(resolved.as_ref(), key).and_then(Value::as_bool) {
                attrs.insert(key.to_owned(), Value::Bool(value));
            }
        }
        attrs
    }

    pub(crate) fn default_run_attrs(
        &self,
        paragraph_style: Option<&str>,
        run_style: Option<&str>,
    ) -> BTreeMap<String, Any> {
        let resolved = self.resolve_paragraph_style(paragraph_style);
        let direct = run_style.map(|id| json!({ "styleId": id }));
        let direct = resolved_text_formatting(direct.as_ref(), self);
        let formatting = merge_text_formatting(resolved.default_run.as_deref(), direct.as_ref());
        object(formatting.as_ref())
            .and_then(|value| {
                payload(
                    value
                        .iter()
                        .map(|(key, value)| (key.clone(), value.clone()))
                        .collect(),
                )
                .ok()
            })
            .unwrap_or_default()
            .into_iter()
            .collect()
    }

    pub(crate) fn new(definitions: Option<&Value>) -> Self {
        let Some(definitions) = object(definitions) else {
            return Self::default();
        };
        let mut styles = BTreeMap::new();
        for style in array(definitions.get("styles")) {
            let Some(style_id) = string(field(Some(style), "styleId")) else {
                continue;
            };
            styles.insert(style_id.to_owned(), style.clone());
        }
        let mut resolver = Self {
            enabled: true,
            styles: Arc::new(styles),
            doc_defaults: definitions.get("docDefaults").cloned(),
            ..Self::default()
        };
        resolver.default_paragraph = resolver.find_default("paragraph").or_else(|| {
            resolver
                .styles
                .contains_key("Normal")
                .then(|| "Normal".to_owned())
        });
        resolver.default_table = resolver.find_default("table");
        resolver.default_character = resolver.find_default("character");
        resolver
    }

    pub(crate) fn for_shape_styles(&self) -> Self {
        let mut styles = self.clone();
        Arc::make_mut(&mut styles.styles).retain(|_, style| {
            matches!(
                style.get("type").and_then(Value::as_str),
                Some("paragraph" | "character")
            )
        });
        styles.default_table = None;
        styles.table_paragraph_formatting = None;
        styles.table_run_formatting = None;
        styles.memo = StyleMemo::default();
        styles
    }

    fn find_default(&self, style_type: &str) -> Option<String> {
        self.styles.iter().find_map(|(id, style)| {
            (string(field(Some(style), "type")) == Some(style_type)
                && truthy(field(Some(style), "default")))
            .then(|| id.clone())
        })
    }

    fn style(&self, style_id: &str) -> Option<&Value> {
        self.styles.get(style_id)
    }

    fn style_chain_contains(&self, style_id: Option<&str>, ancestor_id: &str) -> bool {
        let mut current = style_id;
        let mut seen = HashSet::new();
        while let Some(id) = current {
            if id == ancestor_id {
                return true;
            }
            if !seen.insert(id) {
                break;
            }
            current = string(field(self.style(id), "basedOn"));
        }
        false
    }

    /// The paragraph style a break at the end of a `style_id` paragraph starts (`w:next`): `None`
    /// when it names the same style or no known paragraph style. `None` means the default style.
    #[cfg_attr(not(feature = "wasm"), allow(dead_code))]
    pub(crate) fn next_paragraph_style(&self, style_id: Option<&str>) -> Option<String> {
        let current = style_id.or(self.default_paragraph.as_deref())?;
        let next = string(field(self.style(current), "next"))?;
        (next != current && string(field(self.style(next), "type")) == Some("paragraph"))
            .then(|| next.to_owned())
    }

    /// Whether paragraph style `style_id`, or the default paragraph style when it is `None` or
    /// unknown, numbers its paragraphs: its `numPr`, through `basedOn`, names a list other than 0.
    pub(crate) fn paragraph_style_numbers(&self, style_id: Option<&str>) -> bool {
        let style = self.resolve_paragraph_style(style_id);
        let num_pr = field(style.paragraph.as_ref(), "numPr");
        num_pr.is_some() && number(field(num_pr, "numId")) != Some(0.0)
    }

    fn default_style(&self, style_type: &str) -> Option<&Value> {
        let id = match style_type {
            "paragraph" => self.default_paragraph.as_deref(),
            "table" => self.default_table.as_deref(),
            "character" => self.default_character.as_deref(),
            _ => None,
        };
        id.and_then(|id| self.style(id))
    }

    fn set_table_paragraph_formatting(&mut self, formatting: Option<Value>) -> Option<Value> {
        let previous = std::mem::replace(&mut self.table_paragraph_formatting, formatting);
        let unchanged = match (&previous, &self.table_paragraph_formatting) {
            (None, None) => true,
            (Some(previous), Some(current)) => identical_json(previous, current),
            _ => false,
        };
        if !unchanged {
            self.memo = StyleMemo::default();
        }
        previous
    }

    fn restore_table_paragraph_formatting(&mut self, state: Option<Value>) {
        let _ = self.set_table_paragraph_formatting(state);
    }

    fn set_table_run_formatting(&mut self, formatting: Option<Value>) -> Option<Value> {
        let previous = std::mem::replace(&mut self.table_run_formatting, formatting);
        if previous != self.table_run_formatting {
            self.memo = StyleMemo::default();
        }
        previous
    }

    /// What the style `style_id`, with those it is based on and the defaults of the file, gives a
    /// paragraph for `key`.
    pub(crate) fn given(&self, style_id: Option<&str>, key: &str) -> Option<Any> {
        self.enabled.then_some(())?;
        let style = self.resolve_paragraph_style(style_id);
        let value = field(style.paragraph.as_ref(), key).filter(|value| !value.is_null())?;
        any_from_value(drop_nulls(value.clone())).ok()
    }

    pub(crate) fn paragraph_defaults(
        &self,
        style_id: Option<&str>,
        direct_num_pr: Option<&Value>,
    ) -> JsonObject {
        let mut formatting = style_id.map_or_else(|| json!({}), |id| json!({ "styleId": id }));
        if let Some(num_pr) = direct_num_pr {
            formatting["numPr"] = num_pr.clone();
        }
        let paragraph = json!({ "type": "paragraph", "formatting": formatting, "content": [] });
        para_attrs_to_ppr(paragraph_attrs(&paragraph, self, &[], &[], None))
    }

    fn resolve_paragraph_style(&self, style_id: Option<&str>) -> Arc<ResolvedParagraphStyle> {
        let defined_id = style_id.filter(|id| self.style(id).is_some());
        let mut memo = self
            .memo
            .state
            .lock()
            .unwrap_or_else(|error| error.into_inner());
        let cached = match (style_id, defined_id) {
            (None, _) => memo.paragraphs.absent.as_ref(),
            (_, Some(id)) => memo.paragraphs.styles.get(id),
            _ => memo.paragraphs.undefined.as_ref(),
        };
        if let Some(cached) = cached {
            return Arc::clone(cached);
        }
        let (paragraph, run) = self.resolve_paragraph_style_uncached(style_id);
        let run = run.map(Arc::new);
        let default_character = self
            .default_style("character")
            .and_then(|style| field(Some(style), "rPr"));
        let default_run = if default_character.is_some() {
            merge_style_run_formatting(run.as_deref(), default_character).map(Arc::new)
        } else {
            run.clone()
        };
        let shared_default = default_character.is_none();
        let size = STYLE_MEMO_ENTRY_BYTES
            + defined_id.map_or(0, str::len)
            + [
                paragraph.as_ref(),
                run.as_deref(),
                default_run.as_deref().filter(|_| !shared_default),
            ]
            .into_iter()
            .flatten()
            .map(approx_bytes)
            .sum::<usize>();
        let resolved = Arc::new(ResolvedParagraphStyle {
            paragraph,
            run,
            default_run,
        });
        if memo.bytes + size <= STYLE_MEMO_BYTES {
            memo.bytes += size;
            match (style_id, defined_id) {
                (None, _) => memo.paragraphs.absent = Some(Arc::clone(&resolved)),
                (_, Some(id)) => {
                    memo.paragraphs
                        .styles
                        .insert(id.to_owned(), Arc::clone(&resolved));
                }
                _ => memo.paragraphs.undefined = Some(Arc::clone(&resolved)),
            }
        }
        resolved
    }

    fn resolve_paragraph_style_uncached(
        &self,
        style_id: Option<&str>,
    ) -> (Option<Value>, Option<Value>) {
        let mut paragraph = merge_paragraph_formatting(
            field(self.doc_defaults.as_ref(), "pPr"),
            self.table_paragraph_formatting.as_ref(),
        );
        let mut run = merge_style_run_formatting(
            field(self.doc_defaults.as_ref(), "rPr"),
            self.table_run_formatting.as_ref(),
        );
        let style = style_id
            .and_then(|id| self.style(id))
            .or_else(|| self.default_style("paragraph"));
        if let Some(style) = style {
            paragraph = merge_paragraph_formatting(paragraph.as_ref(), field(Some(style), "pPr"));
            run = merge_style_run_formatting(run.as_ref(), field(Some(style), "rPr"));
        }
        if style_id.is_some() && style.is_none() {
            if let Some(style) = self.default_style("paragraph") {
                paragraph =
                    merge_paragraph_formatting(paragraph.as_ref(), field(Some(style), "pPr"));
                run = merge_style_run_formatting(run.as_ref(), field(Some(style), "rPr"));
            }
        }
        if style_id.is_none() && style.is_none() && self.doc_defaults.is_none() {
            paragraph = merge_paragraph_formatting(
                Some(&json!({
                    "spaceAfter": 160,
                    "lineSpacing": 259,
                    "lineSpacingRule": "auto"
                })),
                self.table_paragraph_formatting.as_ref(),
            );
        }
        (paragraph, run)
    }

    fn resolve_run_style(&self, style_id: Option<&str>) -> Option<Arc<Value>> {
        let defined_id = style_id.filter(|id| self.style(id).is_some());
        let mut memo = self
            .memo
            .state
            .lock()
            .unwrap_or_else(|error| error.into_inner());
        let cached = match defined_id {
            Some(id) => memo.runs.styles.get(id),
            None => memo.runs.unstyled.as_ref(),
        };
        if let Some(cached) = cached {
            return cached.clone();
        }
        let resolved = self.resolve_run_style_uncached(style_id).map(Arc::new);
        let size = STYLE_MEMO_ENTRY_BYTES
            + defined_id.map_or(0, str::len)
            + resolved.as_deref().map_or(0, approx_bytes);
        if memo.bytes + size <= STYLE_MEMO_BYTES {
            memo.bytes += size;
            match defined_id {
                Some(id) => {
                    memo.runs.styles.insert(id.to_owned(), resolved.clone());
                }
                None => memo.runs.unstyled = Some(resolved.clone()),
            }
        }
        resolved
    }

    fn resolve_run_style_uncached(&self, style_id: Option<&str>) -> Option<Value> {
        let mut result = field(self.doc_defaults.as_ref(), "rPr").cloned();
        result = merge_text_formatting(
            result.as_ref(),
            self.default_style("character")
                .and_then(|style| field(Some(style), "rPr")),
        );
        if let Some(style) = style_id.and_then(|id| self.style(id)) {
            result = merge_text_formatting(result.as_ref(), field(Some(style), "rPr"));
        }
        result
    }

    fn run_style_own(&self, style_id: Option<&str>) -> Option<&Value> {
        style_id
            .and_then(|id| self.style(id))
            .and_then(|style| field(Some(style), "rPr"))
    }

    fn run_formatting(
        &self,
        paragraph_run: Option<&Value>,
        direct: Option<&Value>,
    ) -> Option<Value> {
        let style_id = string(field(direct, "styleId"));
        let inherited = merge_style_run_formatting(paragraph_run, self.run_style_own(style_id));
        merge_text_formatting_owned(inherited, direct)
    }

    pub(crate) fn effective_run_formatting(
        &self,
        paragraph_style: Option<&str>,
        direct: Option<&Value>,
    ) -> Option<Value> {
        let paragraph = self.resolve_paragraph_style(paragraph_style);
        self.run_formatting(paragraph.run.as_deref(), direct)
    }
}

fn mark(name: &str, attrs: Vec<(String, Value)>) -> Mark {
    Mark {
        name: name.to_owned(),
        attrs,
    }
}

fn formatting_to_marks(formatting: Option<&Value>) -> Vec<Mark> {
    let mut marks = Vec::new();
    let Some(formatting) = object(formatting) else {
        return marks;
    };
    if truthy(formatting.get("bold")) {
        marks.push(mark("bold", vec![]));
    }
    if truthy(formatting.get("italic")) {
        marks.push(mark("italic", vec![]));
    }
    if let Some(underline) = object(formatting.get("underline"))
        && string(underline.get("style")) != Some("none")
    {
        marks.push(mark(
            "underline",
            ordered_object([
                (
                    "style",
                    underline.get("style").cloned().unwrap_or(Value::Null),
                ),
                ("color", nullish(underline.get("color"))),
            ]),
        ));
    }
    if truthy(formatting.get("strike")) || truthy(formatting.get("doubleStrike")) {
        marks.push(mark(
            "strike",
            ordered_object([(
                "double",
                Value::Bool(truthy(formatting.get("doubleStrike"))),
            )]),
        ));
    }
    if let Some(color) = object(formatting.get("color"))
        && !truthy(color.get("auto"))
    {
        marks.push(mark(
            "textColor",
            ordered_object([
                ("rgb", nullish(color.get("rgb"))),
                ("themeColor", nullish(color.get("themeColor"))),
                ("themeTint", nullish(color.get("themeTint"))),
                ("themeShade", nullish(color.get("themeShade"))),
            ]),
        ));
    }
    let shading_fill =
        object(formatting.get("shading")).and_then(|shading| object(shading.get("fill")));
    let shading_highlight = shading_fill.and_then(|fill| {
        let pattern =
            string(object(formatting.get("shading")).and_then(|shading| shading.get("pattern")));
        (pattern.is_none() || pattern == Some("clear"))
            .then(|| string(fill.get("rgb")))
            .flatten()
            .filter(|_| !truthy(fill.get("auto")))
            .map(|rgb| {
                if rgb.starts_with('#') {
                    rgb.to_owned()
                } else {
                    format!("#{rgb}")
                }
            })
    });
    let highlight = string(formatting.get("highlight"))
        .filter(|value| *value != "none")
        .map(str::to_owned)
        .or(shading_highlight);
    if let Some(highlight) = highlight {
        marks.push(mark(
            "highlight",
            ordered_object([("color", Value::String(highlight))]),
        ));
    }
    if formatting.contains_key("fontSize") || formatting.contains_key("fontSizeCs") {
        marks.push(mark(
            "fontSize",
            ordered_object([
                ("size", nullish(formatting.get("fontSize"))),
                ("sizeCs", nullish(formatting.get("fontSizeCs"))),
            ]),
        ));
    }
    if let Some(font) = object(formatting.get("fontFamily")) {
        marks.push(mark(
            "fontFamily",
            ordered_object([
                ("ascii", nullish(font.get("ascii"))),
                ("hAnsi", nullish(font.get("hAnsi"))),
                ("eastAsia", nullish(font.get("eastAsia"))),
                ("cs", nullish(font.get("cs"))),
                ("asciiTheme", nullish(font.get("asciiTheme"))),
                ("hAnsiTheme", nullish(font.get("hAnsiTheme"))),
                ("eastAsiaTheme", nullish(font.get("eastAsiaTheme"))),
                ("csTheme", nullish(font.get("csTheme"))),
            ]),
        ));
    }
    match string(formatting.get("vertAlign")) {
        Some("superscript") => marks.push(mark("superscript", vec![])),
        Some("subscript") => marks.push(mark("subscript", vec![])),
        _ => {}
    }
    for (key, name) in [
        ("allCaps", "allCaps"),
        ("smallCaps", "smallCaps"),
        ("emboss", "emboss"),
        ("imprint", "imprint"),
        ("shadow", "textShadow"),
        ("outline", "textOutline"),
        ("hidden", "hidden"),
        ("rtl", "rtl"),
    ] {
        if truthy(formatting.get(key)) {
            marks.push(mark(name, vec![]));
        }
    }
    // Document-grid opt-out (w:snapToGrid, default on): only an authored off
    // becomes a mark, mirroring documentToYrs.
    if formatting.get("snapToGrid") == Some(&Value::Bool(false)) {
        marks.push(mark("snapToGrid", vec![]));
    }
    if ["spacing", "position", "scale", "kerning"]
        .iter()
        .any(|key| formatting.contains_key(*key))
    {
        marks.push(mark(
            "characterSpacing",
            ordered_object([
                ("spacing", nullish(formatting.get("spacing"))),
                ("position", nullish(formatting.get("position"))),
                ("scale", nullish(formatting.get("scale"))),
                ("kerning", nullish(formatting.get("kerning"))),
            ]),
        ));
    }
    if ["ligatures", "contextualAlternates"]
        .iter()
        .any(|key| formatting.contains_key(*key))
    {
        marks.push(mark(
            "typography",
            ordered_object([
                ("ligatures", nullish(formatting.get("ligatures"))),
                (
                    "contextualAlternates",
                    nullish(formatting.get("contextualAlternates")),
                ),
            ]),
        ));
    }
    if let Some(value) = string(formatting.get("emphasisMark")).filter(|value| *value != "none") {
        marks.push(mark(
            "emphasisMark",
            ordered_object([("type", Value::String(value.to_owned()))]),
        ));
    }
    if let Some(value) = string(formatting.get("effect")).filter(|value| *value != "none") {
        marks.push(mark(
            "textEffect",
            ordered_object([("effect", Value::String(value.to_owned()))]),
        ));
    }
    if let Some(value) = formatting.get("modernEffects") {
        marks.push(mark(
            "modernTextEffects",
            ordered_object([("effects", value.clone())]),
        ));
    }
    if let Some(value) = formatting.get("styleId") {
        marks.push(mark(
            "runStyle",
            ordered_object([("styleId", value.clone())]),
        ));
    }
    marks
}

/// The story attributes of a paragraph mark's run defaults (`defaultTextFormatting`), lowered as
/// seeding lowers a run's formatting.
pub(crate) fn mark_run_attrs(defaults: &Any) -> Vec<(String, Any)> {
    serde_json::to_value(defaults)
        .ok()
        .and_then(|value| payload(marks_to_attrs(&formatting_to_marks(Some(&value)))).ok())
        .unwrap_or_default()
}

/// Run attributes held as one field of a mark: (attribute, field, `defaultTextFormatting` key).
const MARK_FIELDS: [(&str, &str, &str); 12] = [
    ("typography", "ligatures", "ligatures"),
    ("typography", "contextualAlternates", "contextualAlternates"),
    ("fontSize", "size", "fontSize"),
    ("fontSize", "sizeCs", "fontSizeCs"),
    ("characterSpacing", "spacing", "spacing"),
    ("characterSpacing", "position", "position"),
    ("characterSpacing", "scale", "scale"),
    ("characterSpacing", "kerning", "kerning"),
    ("emphasisMark", "type", "emphasisMark"),
    ("textEffect", "effect", "effect"),
    ("modernTextEffects", "effects", "modernEffects"),
    ("runStyle", "styleId", "styleId"),
];

/// Boolean run attributes that `defaultTextFormatting` spells the same.
const RUN_FLAGS: [&str; 8] = [
    "bold",
    "italic",
    "allCaps",
    "smallCaps",
    "emboss",
    "imprint",
    "hidden",
    "rtl",
];

fn without_nulls(value: &Any) -> Any {
    match value {
        Any::Map(map) => Any::Map(Arc::new(
            map.iter()
                .filter(|(_, value)| **value != Any::Null)
                .map(|(key, value)| (key.clone(), value.clone()))
                .collect(),
        )),
        _ => value.clone(),
    }
}

/// The inverse of [`mark_run_attrs`]: the `defaultTextFormatting` that lowers to the run
/// formatting in `attrs`, kept to what a typed run saves: revisions, hyperlinks and the grid
/// opt-out drop.
pub(crate) fn mark_run_formatting<'a>(
    attrs: impl IntoIterator<Item = (&'a String, &'a Any)>,
) -> Option<Any> {
    let mut formatting: HashMap<String, Any> = HashMap::new();
    for (key, value) in attrs {
        if *value == Any::Null || *value == Any::Bool(false) {
            continue;
        }
        let field = |name: &str| match value {
            Any::Map(map) => map.get(name).filter(|value| **value != Any::Null).cloned(),
            _ => None,
        };
        let (name, carried) = match key.as_str() {
            flag if RUN_FLAGS.contains(&flag) => (flag, Any::Bool(true)),
            "textShadow" => ("shadow", Any::Bool(true)),
            "textOutline" => ("outline", Any::Bool(true)),
            "superscript" | "subscript" => ("vertAlign", Any::from(key.as_str())),
            "underline" | "fontFamily" => (key.as_str(), without_nulls(value)),
            "textColor" => ("color", without_nulls(value)),
            "strike" if field("double") == Some(Any::Bool(true)) => {
                ("doubleStrike", Any::Bool(true))
            }
            "strike" => ("strike", Any::Bool(true)),
            "highlight" => match value {
                Any::Map(_) => match field("color") {
                    Some(color) => ("highlight", color),
                    None => continue,
                },
                Any::String(color) => match color.strip_prefix('#') {
                    Some(rgb) => {
                        let fill = HashMap::from([("rgb".to_owned(), Any::from(rgb))]);
                        let shading =
                            HashMap::from([("fill".to_owned(), Any::Map(Arc::new(fill)))]);
                        ("shading", Any::Map(Arc::new(shading)))
                    }
                    None => (key.as_str(), value.clone()),
                },
                _ => continue,
            },
            _ => {
                for &(_, from, to) in MARK_FIELDS.iter().filter(|(mark, ..)| *mark == key) {
                    if let Some(value) = field(from) {
                        formatting.insert(to.to_owned(), value);
                    }
                }
                continue;
            }
        };
        formatting.insert(name.to_owned(), carried);
    }
    (!formatting.is_empty()).then(|| Any::Map(Arc::new(formatting)))
}

fn mark_attrs(mark: &Mark) -> Value {
    Value::Object(mark.attrs.iter().cloned().collect())
}

fn marks_to_attrs(marks: &[Mark]) -> JsonObject {
    let boolean_marks = [
        "bold",
        "italic",
        "superscript",
        "subscript",
        "allCaps",
        "smallCaps",
        "emboss",
        "imprint",
        "textShadow",
        "textOutline",
        "hidden",
        "rtl",
    ];
    let mut attrs = JsonObject::new();
    for mark in marks {
        if mark.name == "comment" || mark.name == "footnoteRef" {
            continue;
        }
        if boolean_marks.contains(&mark.name.as_str()) {
            attrs.insert(mark.name.clone(), Value::Bool(true));
        } else if mark.name == "snapToGrid" {
            attrs.insert("snapToGrid".to_owned(), Value::Bool(false));
        } else if mark.name == crate::format::RPR_CHANGE {
            attrs.insert(
                mark.name.clone(),
                mark.attrs
                    .iter()
                    .find(|(key, _)| key == "changes")
                    .map(|(_, value)| value.clone())
                    .unwrap_or(Value::Null),
            );
        } else if mark.name == "highlight" {
            attrs.insert(
                "highlight".to_owned(),
                mark.attrs
                    .iter()
                    .find(|(key, _)| key == "color")
                    .map(|(_, value)| value.clone())
                    .unwrap_or(Value::Null),
            );
        } else if mark.name == crate::format::DIRECTION_SCOPES {
            attrs.insert(
                mark.name.clone(),
                mark.attrs
                    .iter()
                    .find(|(key, _)| key == "scopes")
                    .map(|(_, value)| value.clone())
                    .unwrap_or(Value::Null),
            );
        } else if mark.name == "insertion" || mark.name == "deletion" {
            let get = |name: &str| {
                mark.attrs
                    .iter()
                    .find(|(key, _)| key == name)
                    .map(|(_, value)| value.clone())
                    .unwrap_or(Value::Null)
            };
            attrs.insert(
                if mark.name == "insertion" {
                    "ins".to_owned()
                } else {
                    "del".to_owned()
                },
                drop_nulls(json!({
                    "id": get("revisionId"),
                    "author": get("author"),
                    "date": get("date"),
                    "isMovePair": get("isMovePair").as_bool().filter(|value| *value),
                })),
            );
        } else {
            attrs.insert(mark.name.clone(), drop_nulls(mark_attrs(mark)));
        }
    }
    attrs
}

fn marks_key(marks: &[Mark]) -> String {
    let mut values: Vec<String> = marks
        .iter()
        .filter(|mark| mark.name != "hyperlink" && mark.name != "comment")
        .map(|mark| format!("{}:{}", mark.name, ordered_json(&mark.attrs)))
        .collect();
    values.sort();
    values.join("|")
}

fn with_mark(marks: &[Mark], next: Mark) -> Vec<Mark> {
    let name = next.name.clone();
    marks
        .iter()
        .filter(|mark| mark.name != name)
        .cloned()
        .chain(std::iter::once(next))
        .collect()
}

fn text_unit(text: String, marks: &[Mark]) -> InlineUnit {
    InlineUnit {
        pm_size: utf16_len(&text),
        content: UnitContent::Text(text),
        attrs: marks_to_attrs(marks),
        marks: marks.to_vec(),
        direct_formatting: None,
    }
}

fn embed_unit(kind: &str, payload: JsonObject, marks: &[Mark], pm_size: u32) -> InlineUnit {
    InlineUnit {
        content: UnitContent::Embed {
            kind: kind.to_owned(),
            payload,
        },
        attrs: marks_to_attrs(marks),
        pm_size,
        marks: marks.to_vec(),
        direct_formatting: None,
    }
}

fn run_marks(run: &Value, style_formatting: Option<&Value>, styles: &StyleResolver) -> Vec<Mark> {
    let merged = styles.run_formatting(style_formatting, field(Some(run), "formatting"));
    let mut marks = run_marks_from_formatting(run, style_formatting, styles, merged.as_ref());
    if let Some(Value::Array(scopes)) = field(Some(run), crate::format::DIRECTION_SCOPES)
        && !scopes.is_empty()
    {
        let scopes = vec![("scopes".to_owned(), Value::Array(scopes.clone()))];
        marks.push(mark(crate::format::DIRECTION_SCOPES, scopes));
    }
    marks
}

fn run_marks_from_formatting(
    run: &Value,
    style_formatting: Option<&Value>,
    styles: &StyleResolver,
    merged: Option<&Value>,
) -> Vec<Mark> {
    let formatting = field(Some(run), "formatting");
    let style_id = string(field(formatting, "styleId"));
    let run_style = styles.run_style_own(style_id);
    let mut marks = formatting_to_marks(merged);
    let hyperlink_style = style_id.is_some_and(is_hyperlink_style_name)
        || style_id
            .and_then(|id| styles.style(id))
            .and_then(|style| string(field(Some(style), "name")))
            .is_some_and(is_hyperlink_style_name);
    if hyperlink_style {
        for (property, name) in [("color", "textColor"), ("underline", "underline")] {
            if field(formatting, property).is_none()
                && field(run_style, property).is_some()
                && let Some(mark) = marks.iter_mut().find(|mark| mark.name == name)
            {
                mark.attrs
                    .push(("inheritedHyperlink".to_owned(), Value::Bool(true)));
            }
        }
    }
    if let Some(Value::Array(changes)) = field(Some(run), "propertyChanges") {
        let changes: Vec<_> = changes
            .iter()
            .map(|change| {
                let mut change = change.clone();
                let previous =
                    styles.run_formatting(style_formatting, change.get("previousFormatting"));
                let attrs = marks_to_attrs(&formatting_to_marks(previous.as_ref()));
                if let Some(change) = change.as_object_mut() {
                    change.insert(
                        "previousAttributes".to_owned(),
                        serde_json::to_value(attrs).unwrap(),
                    );
                }
                change
            })
            .collect();
        marks.push(mark(
            crate::format::RPR_CHANGE,
            ordered_object([("changes", Value::Array(changes))]),
        ));
    }
    marks
}

/// The attributes seeding gives a run of `formatting` in a paragraph of `paragraph_style`.
fn seed_run_attrs(
    styles: &StyleResolver,
    paragraph_style: Option<&str>,
    formatting: Value,
) -> JsonObject {
    let paragraph = json!({ "type": "paragraph", "formatting": { "styleId": paragraph_style } });
    let run = json!({ "type": "run", "formatting": formatting });
    let style = paragraph_style_formatting(&paragraph, styles, None);
    marks_to_attrs(&run_marks(&run, style.as_deref(), styles))
}

/// What seeding gives an unformatted run carrying only `run_style` in a paragraph of
/// `paragraph_style`, without the run style reference.
fn inherited_run_attrs(
    styles: &StyleResolver,
    paragraph_style: Option<&str>,
    run_style: Option<&str>,
) -> JsonObject {
    let styled = |id: Option<&str>| id.map_or_else(|| json!({}), |id| json!({ "styleId": id }));
    let paragraph = json!({ "type": "paragraph", "formatting": styled(paragraph_style) });
    let run = json!({ "type": "run", "formatting": styled(run_style) });
    let style = paragraph_style_formatting(&paragraph, styles, None);
    let mut attrs = marks_to_attrs(&run_marks(&run, style.as_deref(), styles));
    attrs.remove("runStyle");
    attrs
}

/// What runs inherit under one package's styles.
#[doc(hidden)]
pub struct RunInheritance(StyleResolver);

impl RunInheritance {
    #[doc(hidden)]
    pub fn new(definitions: Option<&Value>) -> Self {
        Self(StyleResolver::new(definitions))
    }

    /// What seeding merges into the marks of a run of `run_style` in a paragraph of
    /// `paragraph_style` before the run's direct formatting.
    #[doc(hidden)]
    pub fn run_attrs(&self, paragraph_style: Option<&str>, run_style: Option<&str>) -> JsonObject {
        self.0.run_attrs(paragraph_style, run_style)
    }

    #[cfg_attr(not(feature = "wasm"), allow(dead_code))]
    #[doc(hidden)]
    pub fn table_run_attrs(
        &mut self,
        paragraph_style: Option<&str>,
        run_style: Option<&str>,
        table_formatting: Value,
    ) -> JsonObject {
        let previous = self.0.set_table_run_formatting(Some(table_formatting));
        let attrs = self.run_attrs(paragraph_style, run_style);
        self.0.set_table_run_formatting(previous);
        attrs
    }

    #[doc(hidden)]
    pub fn paragraph_formatting(
        &mut self,
        paragraph_style: Option<&str>,
        table_formatting: Option<Value>,
    ) -> Option<Value> {
        let previous = self.0.set_table_paragraph_formatting(table_formatting);
        let resolved = self.0.resolve_paragraph_style(paragraph_style);
        let formatting = resolved.paragraph.clone();
        self.0.restore_table_paragraph_formatting(previous);
        formatting
    }

    #[doc(hidden)]
    pub fn table_attrs(&self, table: &Value) -> Value {
        let projected = project_table(table, &self.0, None, 12);
        let rows: Vec<Vec<Value>> = projected
            .rows
            .into_iter()
            .map(|row| {
                row.cells
                    .into_iter()
                    .map(|cell| {
                        json!({
                            "attributes": cell.attrs,
                            "paragraphFormatting": cell.paragraph_formatting,
                            "runFormatting": cell.run_formatting
                        })
                    })
                    .collect()
            })
            .collect();
        json!({ "attributes": projected.attrs, "rows": rows })
    }
}

fn is_hyperlink_style_name(name: &str) -> bool {
    name.eq_ignore_ascii_case("Hyperlink") || name.eq_ignore_ascii_case("FollowedHyperlink")
}

fn emu_to_pixels(value: f64) -> f64 {
    value / 914_400.0 * 96.0
}

fn with_doc_pr(mut payload: JsonObject, content: &Value) -> JsonObject {
    if let Some(properties) = field(Some(content), "drawing").filter(|value| value.is_object()) {
        payload.insert("docPr".to_owned(), properties.clone());
    }
    payload
}

pub(crate) fn image_payload(image: &Value) -> JsonObject {
    let size = field(Some(image), "size");
    let wrap = field(Some(image), "wrap");
    let position = field(Some(image), "position");
    let transform = field(Some(image), "transform");
    let outline = field(Some(image), "outline");
    let wrap_type = string(field(wrap, "type")).unwrap_or_default();
    let wrap_text = string(field(wrap, "wrapText"));
    let horizontal = field(position, "horizontal");
    let vertical = field(position, "vertical");
    let alignment = string(field(horizontal, "alignment"));
    let css_float = if wrap_type == "inline" || wrap_type == "topAndBottom" {
        "none"
    } else if ["square", "tight", "through"].contains(&wrap_type) {
        if wrap_text == Some("left") {
            "right"
        } else if wrap_text == Some("right") {
            "left"
        } else if matches!(alignment, Some("left" | "right")) {
            alignment.unwrap()
        } else {
            "none"
        }
    } else {
        "none"
    };
    let display_mode = if wrap_type == "inline" {
        "inline"
    } else if wrap_type == "topAndBottom" {
        "block"
    } else if matches!(wrap_type, "behind" | "inFront") || css_float != "none" {
        "float"
    } else {
        "block"
    };
    let mut transforms = Vec::new();
    if let Some(rotation) = number(field(transform, "rotation")).filter(|value| *value != 0.0) {
        transforms.push(format!("rotate({rotation}deg)"));
    }
    if truthy(field(transform, "flipH")) {
        transforms.push("scaleX(-1)".to_owned());
    }
    if truthy(field(transform, "flipV")) {
        transforms.push("scaleY(-1)".to_owned());
    }
    let outline_width = number(field(outline, "width")).filter(|value| *value != 0.0);
    let border_width =
        outline_width.map(|value| (value / 914_400.0 * 96.0 * 100.0).round() / 100.0);
    let border_color =
        string(field(field(outline, "color"), "rgb")).map(|value| format!("#{value}"));
    let border_style = outline_width.map(|_| match string(field(outline, "style")) {
        Some("dot" | "sysDot") => "dotted",
        Some(
            "dash" | "lgDash" | "dashDot" | "lgDashDot" | "lgDashDotDot" | "sysDash" | "sysDashDot"
            | "sysDashDotDot",
        ) => "dashed",
        _ => "solid",
    });
    let axis = |axis: Option<&Value>| {
        axis.map(|axis| {
            json!({
                "relativeTo": nullish(field(Some(axis), "relativeTo")),
                "posOffset": nullish(field(Some(axis), "posOffset")),
                "align": nullish(field(Some(axis), "alignment"))
            })
        })
    };
    map_from_value(json!({
        "src": string(field(Some(image), "src")).unwrap_or_default(),
        "alt": nullish(field(Some(image), "alt")),
        "title": nullish(field(Some(image), "title")),
        "width": number(field(size, "width")).filter(|value| *value != 0.0).map(emu_to_pixels),
        "height": number(field(size, "height")).filter(|value| *value != 0.0).map(emu_to_pixels),
        "rId": nullish(field(Some(image), "rId")),
        "wrapType": wrap_type,
        "displayMode": display_mode,
        "cssFloat": css_float,
        "transform": (!transforms.is_empty()).then(|| transforms.join(" ")),
        "distTop": number(field(wrap, "distT")).map(emu_to_pixels),
        "distBottom": number(field(wrap, "distB")).map(emu_to_pixels),
        "distLeft": number(field(wrap, "distL")).map(emu_to_pixels),
        "distRight": number(field(wrap, "distR")).map(emu_to_pixels),
        "position": position.map(|_| json!({
            "horizontal": axis(horizontal),
            "vertical": axis(vertical),
            "relativeHeight": nullish(field(position, "relativeHeight")),
            "behindDoc": nullish(field(position, "behindDoc"))
        })),
        "borderWidth": border_width,
        "borderColor": border_color,
        "borderColorValue": nullish(field(outline, "color")),
        "borderStyle": border_style,
        "wrapText": wrap_text,
        "hlinkHref": nullish(field(Some(image), "hlinkHref")),
        "cropTop": nullish(field(field(Some(image), "crop"), "top")),
        "cropRight": nullish(field(field(Some(image), "crop"), "right")),
        "cropBottom": nullish(field(field(Some(image), "crop"), "bottom")),
        "cropLeft": nullish(field(field(Some(image), "crop"), "left")),
        "shapeType": nullish(field(Some(image), "shapeType")),
        "opacity": nullish(field(Some(image), "opacity")),
        "effectExtentTop": number(field(field(Some(image), "padding"), "top"))
            .map(emu_to_pixels),
        "effectExtentBottom": number(field(field(Some(image), "padding"), "bottom"))
            .map(emu_to_pixels),
        "effectExtentLeft": number(field(field(Some(image), "padding"), "left"))
            .map(emu_to_pixels),
        "effectExtentRight": number(field(field(Some(image), "padding"), "right"))
            .map(emu_to_pixels),
        "layoutInCell": nullish(field(Some(image), "layoutInCell")),
        "noChangeAspect": nullish(field(Some(image), "noChangeAspect")),
        "allowOverlap": nullish(field(Some(image), "allowOverlap")),
        "horizontalRule": nullish(field(Some(image), "horizontalRule"))
    }))
}

fn shape_payload(shape: &Value, source: &BTreeMap<String, String>) -> JsonObject {
    map_from_value(json!({ "shapeJson": source_json(shape, source) }))
}

pub(crate) fn chart_payload(chart: &Value, source: &BTreeMap<String, String>) -> JsonObject {
    let size = field(Some(chart), "size");
    map_from_value(json!({
        "chartJson": source_json(chart, source),
        "chartType": nullish(field(Some(chart), "chartType")),
        "title": nullish(field(Some(chart), "title")),
        "width": number(field(size, "width")).map(emu_to_pixels).filter(|value| *value > 0.0).unwrap_or(320.0),
        "height": number(field(size, "height")).map(emu_to_pixels).filter(|value| *value > 0.0).unwrap_or(220.0),
        "rId": nullish(field(Some(chart), "rId")),
        "path": nullish(field(Some(chart), "path"))
    }))
}

pub(crate) fn numeric_field_instruction(instruction: &str) -> bool {
    let instruction = instruction.trim();
    !instruction.is_empty() && instruction.bytes().all(|byte| byte.is_ascii_digit())
}

fn flat_field_result(field_value: &Value) -> &[Value] {
    let key = if string(field(Some(field_value), "type")) == Some("simpleField") {
        "content"
    } else {
        "fieldResult"
    };
    array(field(Some(field_value), key))
}

fn structured_field_result(field_value: &Value) -> Option<&[Value]> {
    field(field(Some(field_value), "structuredResult"), "inline")?
        .as_array()
        .map(Vec::as_slice)
}

pub(crate) fn is_closed_pageref(value: &Value) -> bool {
    value["type"] == "complexField"
        && value["fieldType"] == "PAGEREF"
        && ["structuredCode", "structuredResult"]
            .into_iter()
            .all(|key| part_block_count(value, key) == Some(None))
}

pub(crate) fn unlinked_toc_entry_runs(value: &Value) -> Option<&[Value]> {
    if value["type"] != "complexField"
        || value["fieldType"] != "TOC"
        || part_block_count(value, "structuredCode")?.is_some()
        || part_block_count(value, "structuredResult")?.is_none()
    {
        return None;
    }
    let (page, label) = structured_field_result(value)?.split_last()?;
    (is_closed_pageref(page)
        && label.last()?.get("content")?.as_array()?.last()?["type"] == "tab"
        && label.iter().all(|run| {
            run["type"] == "run"
                && array(run.get("content"))
                    .iter()
                    .all(|item| matches!(item["type"].as_str(), Some("text" | "tab")))
        }))
    .then_some(label)
}

fn field_result_runs(field_value: &Value, projected: bool) -> &[Value] {
    match projected {
        true if unlinked_toc_entry_runs(field_value).is_some() => &[],
        true => structured_field_result(field_value).unwrap_or(&[]),
        false => flat_field_result(field_value),
    }
}

pub(crate) fn field_result_formatting(field_value: &Value) -> Option<&Value> {
    field_formatting_from_runs(field_value, flat_field_result(field_value))
}

fn field_formatting_from_runs<'a>(field_value: &'a Value, runs: &'a [Value]) -> Option<&'a Value> {
    first_field_run_formatting(runs).or_else(|| {
        (string(field(Some(field_value), "type")) == Some("complexField"))
            .then(|| field(Some(field_value), "formatting"))
            .flatten()
    })
}

fn first_field_run_formatting(runs: &[Value]) -> Option<&Value> {
    runs.iter()
        .filter(|child| string(field(Some(child), "type")) == Some("run"))
        .find_map(|child| field(Some(child), "formatting"))
}

fn cached_run_texts(run: &Value) -> impl Iterator<Item = &str> {
    array(field(Some(run), "content"))
        .iter()
        .filter(|content| string(field(Some(content), "type")) == Some("text"))
        .filter_map(|content| string(field(Some(content), "text")))
}

fn cached_result_children(field_value: &Value) -> impl DoubleEndedIterator<Item = &Value> {
    let structured = structured_field_result(field_value);
    structured
        .unwrap_or_else(|| flat_field_result(field_value))
        .iter()
        .filter(move |child| {
            structured.is_some() || string(field(Some(child), "type")) == Some("run")
        })
}

#[derive(Clone, Copy, PartialEq, Eq)]
enum CachedResultScope {
    Owner,
    OwnerHyperlink,
    OwnerSimpleField,
    Container,
    Nested,
}

fn cached_result_text(
    field_value: &Value,
    runs: &[Value],
    style_formatting: Option<&Value>,
    styles: Option<&StyleResolver>,
    projected: bool,
    show_hidden_text: bool,
) -> (String, Option<String>) {
    let owner_runs = runs
        .iter()
        .filter(|run| string(field(Some(run), "type")) == Some("run"));
    let cached_text: String = owner_runs.clone().flat_map(cached_run_texts).collect();
    let Some(inline) = structured_field_result(field_value) else {
        return (cached_text, None);
    };
    let default_character = styles.and_then(|styles| styles.default_style("character"));
    let default_character_id = string(field(default_character, "styleId"));
    let default_run = field(default_character, "rPr")
        .and_then(|formatting| merge_style_run_formatting(style_formatting, Some(formatting)));
    let flattened_complex_result =
        !projected && string(field(Some(field_value), "type")) == Some("complexField");
    let mut owner_runs = owner_runs.peekable();
    let mut pending: Vec<_> = inline
        .iter()
        .rev()
        .map(|child| (child, CachedResultScope::Owner))
        .collect();
    let mut fragments = Vec::new();
    let mut has_nested_result = false;
    while let Some((node, scope)) = pending.pop() {
        let kind = string(field(Some(node), "type"));
        let (children, child_scope) = match kind {
            Some("run") => {
                if matches!(
                    scope,
                    CachedResultScope::Owner
                        | CachedResultScope::OwnerHyperlink
                        | CachedResultScope::OwnerSimpleField
                ) && let Some(run) =
                    owner_runs.next_if(|run| cached_run_texts(run).eq(cached_run_texts(node)))
                {
                    fragments.extend(cached_run_texts(run));
                } else if matches!(
                    scope,
                    CachedResultScope::Nested | CachedResultScope::OwnerSimpleField
                ) {
                    if !show_hidden_text {
                        let direct = field(Some(node), "formatting");
                        let style_id = string(field(direct, "styleId"));
                        let inherited = if let (Some(styles), Some(default_id)) =
                            (styles, default_character_id)
                            && boolean(field(styles.run_style_own(style_id), "hidden"))
                                == Some(true)
                            && styles.style_chain_contains(style_id, default_id)
                        {
                            style_formatting
                        } else {
                            default_run.as_ref().or(style_formatting)
                        };
                        let formatting =
                            styles.and_then(|styles| styles.run_formatting(inherited, direct));
                        if boolean(field(formatting.as_ref().or(direct), "hidden")) == Some(true) {
                            continue;
                        }
                    }
                    fragments.extend(cached_run_texts(node));
                }
                continue;
            }
            Some("complexField" | "simpleField") => {
                let owner_simple_field =
                    scope == CachedResultScope::Owner && kind == Some("simpleField");
                if projected && owner_simple_field {
                    continue;
                }
                has_nested_result = true;
                let result_scope = if flattened_complex_result && owner_simple_field {
                    CachedResultScope::OwnerSimpleField
                } else {
                    CachedResultScope::Nested
                };
                pending.extend(
                    cached_result_children(node)
                        .rev()
                        .map(|child| (child, result_scope)),
                );
                continue;
            }
            Some("inlineSdt") => (field(Some(node), "content"), CachedResultScope::Container),
            Some("hyperlink") => {
                let children = field(Some(node), "structuredChildren")
                    .filter(|value| !value.is_null())
                    .or_else(|| field(Some(node), "children"));
                if projected && scope == CachedResultScope::Owner {
                    pending.extend(
                        array(children)
                            .iter()
                            .rev()
                            .filter(|child| {
                                string(field(Some(child), "type")) == Some("inlineSdt")
                                    && !has_tracked_control(child, false, false)
                            })
                            .map(|child| (child, CachedResultScope::Container)),
                    );
                    continue;
                }
                let child_scope = if flattened_complex_result && scope == CachedResultScope::Owner {
                    CachedResultScope::OwnerHyperlink
                } else {
                    CachedResultScope::Container
                };
                (children, child_scope)
            }
            _ => continue,
        };
        let child_scope = if matches!(
            scope,
            CachedResultScope::Nested | CachedResultScope::OwnerSimpleField
        ) {
            CachedResultScope::Nested
        } else {
            child_scope
        };
        pending.extend(
            array(children)
                .iter()
                .rev()
                .map(|child| (child, child_scope)),
        );
    }
    let nested_text = has_nested_result.then(|| {
        fragments.extend(owner_runs.flat_map(cached_run_texts));
        fragments.into_iter().collect()
    });
    (cached_text, nested_text)
}

pub(crate) fn nested_field_display_text(
    field_value: &Value,
    projected_children: bool,
) -> Option<String> {
    cached_result_text(
        field_value,
        field_result_runs(field_value, projected_children),
        None,
        None,
        projected_children,
        true,
    )
    .1
}

#[cfg(test)]
fn field_display_text(
    field_value: &Value,
    show_hidden_text: bool,
    projected_children: bool,
) -> String {
    let (cached_text, nested_text) = cached_result_text(
        field_value,
        field_result_runs(field_value, projected_children),
        None,
        None,
        projected_children,
        show_hidden_text,
    );
    nested_text.unwrap_or(cached_text)
}

fn field_payload(
    field_value: &Value,
    style_formatting: Option<&Value>,
    styles: &StyleResolver,
    source: &BTreeMap<String, String>,
) -> (JsonObject, Vec<Mark>) {
    field_payload_with_projection(field_value, style_formatting, styles, source, false)
}

fn field_payload_with_projection(
    field_value: &Value,
    style_formatting: Option<&Value>,
    styles: &StyleResolver,
    source: &BTreeMap<String, String>,
    projected: bool,
) -> (JsonObject, Vec<Mark>) {
    let kind = string(field(Some(field_value), "type")).unwrap_or_default();
    let runs = field_result_runs(field_value, projected);
    let (cached_text, nested_text) = cached_result_text(
        field_value,
        runs,
        style_formatting,
        Some(styles),
        projected,
        false,
    );
    let has_cached_result = !cached_text.is_empty();
    let display_text = nested_text.unwrap_or(cached_text);
    let formatting = field_formatting_from_runs(field_value, runs);
    let merged = merge_text_formatting(style_formatting, formatting);
    (
        map_from_value(json!({
            "fieldType": nullish(field(Some(field_value), "fieldType")),
            "instruction": nullish(field(Some(field_value), "instruction")),
            "displayText": display_text,
            "fieldKind": if kind == "simpleField" { "simple" } else { "complex" },
            "fldLock": boolean(field(Some(field_value), "fldLock")).unwrap_or(false),
            "dirty": boolean(field(Some(field_value), "dirty")).unwrap_or(false),
            "displayMode": string(field(field(Some(field_value), "fieldTree"), "displayMode")).unwrap_or("result"),
            "hasCachedResult": has_cached_result,
            "fieldData": source_json(field_value, source),
            "modelKind": "field"
        })),
        formatting_to_marks(merged.as_ref()),
    )
}

/// The sequences of SEQ fields nested anywhere in a field's code or result.
pub(crate) fn nested_sequence_names(field_value: &Value) -> Vec<String> {
    let mut names = Vec::new();
    let mut seen = HashSet::new();
    let mut pending = Vec::new();
    if let Value::Object(map) = field_value {
        pending.extend(map.values().rev().map(|value| (value, false)));
    }
    while let Some((value, scanned_hyperlink)) = pending.pop() {
        match value {
            Value::Object(map) => {
                if matches!(
                    string(map.get("type")),
                    Some("complexField" | "simpleField")
                ) && let Some(name) = string(map.get("instruction"))
                    .and_then(docx_layout::sequence_fields::sequence_name)
                    && seen.insert(name.clone())
                {
                    names.push(name);
                }
                // Fields nested past the parser's limit stay raw runs of their parent field.
                if string(map.get("type")) == Some("complexField") {
                    for runs in [map.get("fieldCode"), map.get("fieldResult")] {
                        let (mut instructions, mut raw) = (Vec::new(), Vec::new());
                        for run in array(runs) {
                            raw_field_sequence_names(run, &mut instructions, &mut raw);
                        }
                        names.extend(raw.into_iter().filter(|name| seen.insert(name.clone())));
                    }
                }
                if string(map.get("type")) == Some("hyperlink") && !scanned_hyperlink {
                    names.extend(
                        hyperlink_sequence_names(value)
                            .into_iter()
                            .filter(|name| seen.insert(name.clone())),
                    );
                }
                let scanned_hyperlink =
                    scanned_hyperlink || string(map.get("type")) == Some("hyperlink");
                pending.extend(map.values().rev().map(|value| (value, scanned_hyperlink)));
            }
            Value::Array(values) => {
                pending.extend(values.iter().rev().map(|value| (value, scanned_hyperlink)))
            }
            _ => {}
        }
    }
    names
}

pub(crate) fn hyperlink_sequence_names(hyperlink: &Value) -> Vec<String> {
    let mut pending = vec![hyperlink];
    let mut instructions: Vec<Option<String>> = Vec::new();
    let mut names = Vec::new();
    while let Some(node) = pending.pop() {
        let kind = string(field(Some(node), "type"));
        match kind {
            Some("hyperlink") => {
                let children = field(Some(node), "structuredChildren")
                    .or_else(|| field(Some(node), "children"));
                pending.extend(array(children).iter().rev());
            }
            Some("inlineSdt" | "insertion" | "deletion" | "moveFrom" | "moveTo") => {
                pending.extend(array(field(Some(node), "content")).iter().rev());
            }
            Some("simpleField" | "complexField") => {
                names.extend(
                    string(field(Some(node), "instruction"))
                        .and_then(docx_layout::sequence_fields::sequence_name),
                );
                let tree = field(Some(node), "fieldTree");
                let result = field(field(Some(node), "structuredResult"), "inline")
                    .or_else(|| field(field(tree, "result"), "inline"))
                    .or_else(|| {
                        field(
                            Some(node),
                            if kind == Some("simpleField") {
                                "content"
                            } else {
                                "fieldResult"
                            },
                        )
                    });
                pending.extend(array(result).iter().rev());
                if kind == Some("complexField") {
                    let code = field(field(Some(node), "structuredCode"), "inline")
                        .or_else(|| field(field(tree, "code"), "inline"))
                        .or_else(|| field(Some(node), "fieldCode"));
                    pending.extend(array(code).iter().rev());
                }
            }
            Some("run") => {}
            _ => continue,
        }
        if kind != Some("run") {
            continue;
        }
        raw_field_sequence_names(node, &mut instructions, &mut names);
    }
    names
}

/// SEQ names of the fields a run opens as raw `fldChar` and `instrText` content.
fn raw_field_sequence_names(
    run: &Value,
    instructions: &mut Vec<Option<String>>,
    names: &mut Vec<String>,
) {
    for content in array(field(Some(run), "content")) {
        let instruction = match string(field(Some(content), "type")) {
            Some("fieldChar") => match string(field(Some(content), "charType")) {
                Some("begin") => {
                    instructions.push(Some(String::new()));
                    None
                }
                Some("separate") => instructions.last_mut().and_then(Option::take),
                Some("end") => instructions.pop().flatten(),
                _ => None,
            },
            Some("instrText") => {
                if let Some(Some(instruction)) = instructions.last_mut() {
                    instruction.push_str(string(field(Some(content), "text")).unwrap_or_default());
                }
                None
            }
            _ => None,
        };
        names.extend(
            instruction
                .as_deref()
                .and_then(docx_layout::sequence_fields::sequence_name),
        );
    }
}

fn math_payload(math: &Value) -> JsonObject {
    map_from_value(json!({
        "display": nullish(field(Some(math), "display")),
        "ommlXml": nullish(field(Some(math), "ommlXml")),
        "plainText": string(field(Some(math), "plainText")).unwrap_or_default()
    }))
}

fn hyperlink_mark(hyperlink: &Value) -> Mark {
    let href = string(field(Some(hyperlink), "href"))
        .filter(|value| !value.is_empty())
        .map(str::to_owned)
        .or_else(|| {
            string(field(Some(hyperlink), "anchor"))
                .filter(|value| !value.is_empty())
                .map(|value| format!("#{value}"))
        })
        .unwrap_or_default();
    let mut attrs = ordered_object([
        ("href", Value::String(href)),
        ("tooltip", nullish(field(Some(hyperlink), "tooltip"))),
        ("rId", nullish(field(Some(hyperlink), "rId"))),
    ]);
    if let Some(Value::Bool(history)) = field(Some(hyperlink), "history") {
        attrs.push(("history".to_owned(), Value::Bool(*history)));
    }
    mark("hyperlink", attrs)
}

fn note_ref_unit(id: &Value, note_type: &str, marks: &[Mark]) -> InlineUnit {
    let note_mark = mark(
        "footnoteRef",
        ordered_object([
            ("id", Value::String(js_string(id))),
            ("noteType", Value::String(note_type.to_owned())),
        ]),
    );
    let all_marks: Vec<Mark> = marks
        .iter()
        .cloned()
        .chain(std::iter::once(note_mark))
        .collect();
    embed_unit(
        "noteRef",
        map_from_value(if note_type == "endnote" {
            json!({ "endnoteRefId": id })
        } else {
            json!({ "footnoteRefId": id })
        }),
        &all_marks,
        1,
    )
}

/// The marks a drawing keeps: hidden text and its tracked insertion or deletion.
fn drawing_marks(marks: &[Mark]) -> Vec<Mark> {
    marks
        .iter()
        .filter(|mark| {
            matches!(
                mark.name.as_str(),
                "hidden" | "insertion" | "deletion" | "hyperlink"
            )
        })
        .cloned()
        .collect()
}

/// Returns nonempty text emitted by a run content node.
fn run_content_text(content: &Value) -> Option<&str> {
    string(field(Some(content), "text")).filter(|text| !text.is_empty())
}

/// Whether a run break emits an inline unit.
fn run_content_is_text_wrapping_break(content: &Value) -> bool {
    string(field(Some(content), "breakType")).is_none_or(|kind| kind == "textWrapping")
}

/// Parses a run symbol's Unicode scalar value.
fn run_content_symbol_char(content: &Value) -> Option<char> {
    string(field(Some(content), "char"))
        .and_then(|value| u32::from_str_radix(value, 16).ok())
        .and_then(char::from_u32)
}

/// Counts emitted units without lowering a run content node.
fn run_content_unit_count(content: &Value) -> usize {
    match string(field(Some(content), "type")).unwrap_or_default() {
        "text" => usize::from(run_content_text(content).is_some()),
        "break" => usize::from(run_content_is_text_wrapping_break(content)),
        "symbol" => usize::from(run_content_symbol_char(content).is_some()),
        "footnoteRef" | "endnoteRef" => usize::from(field(Some(content), "id").is_some()),
        "tab" | "softHyphen" | "noBreakHyphen" | "commentReference" | "drawing"
        | "horizontalRule" | "shape" | "chart" | "opaqueDrawing" => 1,
        _ => 0,
    }
}

/// Measures emitted UTF-16 text and single-width embeds without lowering.
fn run_content_width(content: &Value) -> u32 {
    match string(field(Some(content), "type")).unwrap_or_default() {
        "text" => run_content_text(content).map(utf16_len).unwrap_or_default(),
        "symbol" => run_content_symbol_char(content)
            .map(|codepoint| codepoint.len_utf16() as u32)
            .unwrap_or_default(),
        _ => run_content_unit_count(content) as u32,
    }
}

fn run_content_to_units(
    content: &Value,
    marks: &[Mark],
    source: &BTreeMap<String, String>,
) -> Vec<InlineUnit> {
    match string(field(Some(content), "type")).unwrap_or_default() {
        "text" => run_content_text(content)
            .map(|text| vec![text_unit(text.to_owned(), marks)])
            .unwrap_or_default(),
        "tab" => vec![text_unit("\t".to_owned(), marks)],
        "break" if run_content_is_text_wrapping_break(content) => {
            vec![embed_unit("break", JsonObject::new(), marks, 1)]
        }
        "softHyphen" => vec![text_unit("\u{00ad}".to_owned(), marks)],
        "noBreakHyphen" => vec![text_unit("\u{2011}".to_owned(), marks)],
        "symbol" => {
            let Some(codepoint) = run_content_symbol_char(content) else {
                return vec![];
            };
            let font = string(field(Some(content), "font"))
                .filter(|value| !value.is_empty())
                .map(|value| Value::String(value.to_owned()))
                .unwrap_or(Value::Null);
            let symbol_mark = mark(
                "fontFamily",
                ordered_object([
                    ("ascii", font.clone()),
                    ("hAnsi", font.clone()),
                    ("eastAsia", font.clone()),
                    ("cs", font),
                    ("asciiTheme", Value::Null),
                    ("hAnsiTheme", Value::Null),
                    ("eastAsiaTheme", Value::Null),
                    ("csTheme", Value::Null),
                ]),
            );
            vec![text_unit(
                codepoint.to_string(),
                &with_mark(marks, symbol_mark),
            )]
        }
        "commentReference" => {
            let mut value = json!({
                "fieldType": "COMMENT",
                "instruction": "",
                "displayText": "",
                "fieldKind": "simple",
                "fldLock": false,
                "dirty": false,
                "displayMode": "result",
                "hasCachedResult": false,
                "modelKind": "commentReference"
            });
            if let Some(id) = field(Some(content), "id") {
                value
                    .as_object_mut()
                    .unwrap()
                    .insert("commentId".to_owned(), id.clone());
            }
            let revisions: Vec<Mark> = marks
                .iter()
                .filter(|mark| matches!(mark.name.as_str(), "insertion" | "deletion"))
                .cloned()
                .collect();
            vec![embed_unit("field", map_from_value(value), &revisions, 1)]
        }
        "drawing" => vec![embed_unit(
            "image",
            with_doc_pr(
                image_payload(field(Some(content), "image").unwrap_or(&Value::Null)),
                content,
            ),
            &drawing_marks(marks),
            1,
        )],
        "horizontalRule" => vec![embed_unit(
            "horizontalRule",
            map_from_value(json!({"rule": field(Some(content), "rule")})),
            marks,
            1,
        )],
        "shape" => vec![embed_unit(
            "shape",
            with_doc_pr(
                shape_payload(
                    field(Some(content), "shape").unwrap_or(&Value::Null),
                    source,
                ),
                content,
            ),
            &drawing_marks(marks),
            1,
        )],
        "chart" => vec![embed_unit(
            "chart",
            with_doc_pr(
                chart_payload(
                    field(Some(content), "chart").unwrap_or(&Value::Null),
                    source,
                ),
                content,
            ),
            &drawing_marks(marks),
            1,
        )],
        "opaqueDrawing" => {
            let mut payload = map_from_value(json!({
                "kind": field(Some(content), "kind").cloned().unwrap_or(Value::Null),
                "xml": field(Some(content), "xml").cloned().unwrap_or(Value::Null),
            }));
            if let Some(preview) = field(Some(content), "preview").filter(|value| value.is_object())
            {
                payload.insert("preview".to_owned(), json!(image_payload(preview)));
            }
            if let Some(previews) = field(Some(content), "previews").and_then(Value::as_array) {
                payload.insert(
                    "previews".to_owned(),
                    json!(previews.iter().map(image_payload).collect::<Vec<_>>()),
                );
            }
            if let Some(text_box) =
                field(Some(content), "textBox").filter(|value| value.is_object())
            {
                payload.insert(
                    "textBoxJson".to_owned(),
                    Value::String(source_json(text_box, source)),
                );
            }
            vec![embed_unit(
                "opaqueDrawing",
                with_doc_pr(payload, content),
                &drawing_marks(marks),
                1,
            )]
        }
        "footnoteRef" => field(Some(content), "id")
            .map(|id| note_ref_unit(id, "footnote", marks))
            .into_iter()
            .collect(),
        "endnoteRef" => field(Some(content), "id")
            .map(|id| note_ref_unit(id, "endnote", marks))
            .into_iter()
            .collect(),
        _ => vec![],
    }
}

fn run_to_units(
    run: &Value,
    style_formatting: Option<&Value>,
    styles: &StyleResolver,
    extra_marks: &[Mark],
    source: &BTreeMap<String, String>,
) -> Vec<InlineUnit> {
    let marks: Vec<Mark> = run_marks(run, style_formatting, styles)
        .into_iter()
        .chain(extra_marks.iter().cloned())
        .collect();
    let direct = field(Some(run), "formatting").map(|formatting| Arc::new(formatting.clone()));
    array(field(Some(run), "content"))
        .iter()
        .flat_map(|content| {
            let mut units = run_content_to_units(content, &marks, source);
            let replayed = match string(field(Some(content), "type")) {
                Some("shape") => field(field(Some(content), "shape"), "drawingRunXml")
                    .and_then(Value::as_str)
                    .is_some(),
                Some("opaqueDrawing") => string(field(Some(content), "kind")) == Some("drawingRun"),
                _ => false,
            };
            if replayed {
                for unit in &mut units {
                    if let UnitContent::Embed { payload, .. } = &mut unit.content {
                        payload.insert(
                            "sourceRun".to_owned(),
                            json!({
                                "formatting": field(Some(run), "formatting").cloned().unwrap_or_else(|| json!({})),
                                "attributes": unit.attrs,
                                "propertyChanges": field(Some(run), "propertyChanges"),
                            }),
                        );
                    }
                }
            }
            units
        })
        .map(|mut unit| {
            unit.direct_formatting = direct.clone();
            unit
        })
        .collect()
}

fn has_tracked_control(value: &Value, control: bool, revision: bool) -> bool {
    let mut pending = vec![(value, control, revision)];
    while let Some((node, control, revision)) = pending.pop() {
        let kind = string(field(Some(node), "type"));
        let control = control || kind == Some("inlineSdt");
        let revision =
            revision || matches!(kind, Some("insertion" | "deletion" | "moveFrom" | "moveTo"));
        if control && revision {
            return true;
        }
        let children = match kind {
            Some("inlineSdt" | "insertion" | "deletion" | "moveFrom" | "moveTo") => {
                field(Some(node), "content")
            }
            Some("hyperlink") => {
                field(Some(node), "structuredChildren").or_else(|| field(Some(node), "children"))
            }
            _ => None,
        };
        pending.extend(
            array(children)
                .iter()
                .map(|child| (child, control, revision)),
        );
    }
    false
}

/// The source runs of a page reference in a hyperlink, on its field embed.
pub(crate) const LINK_RUNS: &str = "linkRuns";

/// The page number that the page reference in a link `map` shows.
pub(crate) fn linked_number<T: ReadTxn>(map: &yrs::MapRef, txn: &T) -> Option<String> {
    map.contains_key(txn, LINK_RUNS)
        .then(|| crate::map_string(map, txn, "displayText"))
        .flatten()
        .filter(|number| !number.is_empty())
}

/// A page reference in a hyperlink.
struct PageReferenceRuns {
    code: String,
    locked: bool,
    dirty: bool,
    /// The indexes of the runs that hold its result.
    result: Vec<usize>,
    /// How many runs it takes.
    count: usize,
}

/// The page reference whose runs start `children` of a hyperlink. One whose result is more than
/// text of one look stays text.
fn page_reference_runs(children: &[Value]) -> Option<PageReferenceRuns> {
    let mut code = String::new();
    let mut flags = (false, false);
    let mut result: Vec<usize> = Vec::new();
    let mut stage = "";
    for (index, run) in children.iter().enumerate() {
        if string(field(Some(run), "type")) != Some("run")
            || ["propertyChanges", crate::format::DIRECTION_SCOPES]
                .iter()
                .any(|key| !array(field(Some(run), key)).is_empty())
        {
            return None;
        }
        for content in array(field(Some(run), "content")) {
            let text = string(field(Some(content), "text")).unwrap_or_default();
            let kind = string(field(Some(content), "type")).unwrap_or_default();
            match (stage, kind, string(field(Some(content), "charType"))) {
                ("", "fieldChar", Some("begin")) if field(Some(content), "formData").is_none() => {
                    stage = "begin";
                    flags = (
                        truthy(field(Some(content), "fldLock")),
                        truthy(field(Some(content), "dirty")),
                    );
                }
                ("begin", "instrText", _) => code.push_str(text),
                ("begin", "fieldChar", Some("separate")) => stage = "separate",
                ("separate", "text", _) if !text.is_empty() => {
                    if result.last() != Some(&index) {
                        result.push(index);
                    }
                }
                ("separate", "fieldChar", Some("end")) => stage = "end",
                _ => return None,
            }
        }
        match stage {
            "" => return None,
            "end" => {
                let formatting = field(Some(&children[*result.first()?]), "formatting");
                if docx_parse::parse_field_type(&code) != "PAGEREF"
                    || result
                        .iter()
                        .any(|&run| field(Some(&children[run]), "formatting") != formatting)
                {
                    return None;
                }
                return Some(PageReferenceRuns {
                    code,
                    locked: flags.0,
                    dirty: flags.1,
                    result,
                    count: index + 1,
                });
            }
            _ => {}
        }
    }
    None
}

/// The [`page_reference_runs`] of `children`: as a field, the index of the run its result shows,
/// and how many runs it takes.
pub(crate) fn linked_page_reference(children: &[Value]) -> Option<(Value, usize, usize)> {
    let runs = page_reference_runs(children)?;
    let shown = *runs.result.first()?;
    let text: String = runs
        .result
        .iter()
        .flat_map(|&run| cached_run_texts(&children[run]))
        .collect();
    let mut run = json!({
        "type": "run",
        "content": [{"type": "text", "text": text}],
    });
    if let Some(formatting) = field(Some(&children[shown]), "formatting") {
        run["formatting"] = formatting.clone();
    }
    let mut reference = json!({
        "type": "complexField",
        "instruction": runs.code.trim(),
        "fieldType": "PAGEREF",
        "fieldCode": [],
        "fieldResult": [run],
        "fieldTree": {"version": 1, "displayMode": "result"},
    });
    for (key, set) in [("fldLock", runs.locked), ("dirty", runs.dirty)] {
        if set {
            reference[key] = Value::Bool(true);
        }
    }
    Some((reference, shown, runs.count))
}

/// The `displayText` and `fieldData` of the page reference with these [`LINK_RUNS`].
pub(crate) fn linked_page_reference_text(runs: &str) -> Option<[String; 2]> {
    let children: Vec<Value> = serde_json::from_str(runs).ok()?;
    let (reference, ..) = linked_page_reference(&children)?;
    Some([linked_page_reference_shows(&reference), js_json(&reference)])
}

/// The [`field_payload`] of a page `reference` in a hyperlink, with the `runs` it stands for.
fn linked_page_reference_payload(reference: &Value, runs: &[Value]) -> JsonObject {
    let runs: Vec<String> = runs.iter().map(js_json).collect();
    let set = |key: &str| Value::Bool(truthy(field(Some(reference), key)));
    [
        ("fieldType", reference["fieldType"].clone()),
        ("instruction", reference["instruction"].clone()),
        ("displayText", linked_page_reference_shows(reference).into()),
        ("fieldKind", "complex".into()),
        ("fldLock", set("fldLock")),
        ("dirty", set("dirty")),
        ("displayMode", "result".into()),
        ("hasCachedResult", true.into()),
        ("fieldData", js_json(reference).into()),
        ("modelKind", "field".into()),
        (LINK_RUNS, format!("[{}]", runs.join(",")).into()),
    ]
    .into_iter()
    .map(|(key, value)| (key.to_owned(), value))
    .collect()
}

fn linked_page_reference_shows(reference: &Value) -> String {
    array(field(Some(reference), "fieldResult"))
        .iter()
        .flat_map(cached_run_texts)
        .collect()
}

fn hyperlink_to_units(
    hyperlink: &Value,
    style_formatting: Option<&Value>,
    styles: &StyleResolver,
    extra_marks: &[Mark],
    source: &BTreeMap<String, String>,
    opaque_sequences: &mut Vec<String>,
) -> Vec<InlineUnit> {
    let mut units = Vec::new();
    let link = hyperlink_mark(hyperlink);
    let children = array(
        field(Some(hyperlink), "structuredChildren").or_else(|| field(Some(hyperlink), "children")),
    );
    let mut index = 0;
    while let Some(child) = children.get(index) {
        if let Some((reference, shown, runs)) = linked_page_reference(&children[index..]) {
            let payload = linked_page_reference_payload(&reference, &children[index..index + runs]);
            let marks: Vec<Mark> = run_marks(&children[index + shown], style_formatting, styles)
                .into_iter()
                .chain(extra_marks.iter().cloned())
                .chain(std::iter::once(link.clone()))
                .collect();
            units.push(embed_unit("field", payload, &marks, 1));
            index += runs;
            continue;
        }
        index += 1;
        match string(field(Some(child), "type")).unwrap_or_default() {
            "run" => {
                let marks: Vec<Mark> = extra_marks
                    .iter()
                    .cloned()
                    .chain(std::iter::once(link.clone()))
                    .collect();
                units.extend(run_to_units(
                    child,
                    style_formatting,
                    styles,
                    &marks,
                    source,
                ));
            }
            "simpleField" | "complexField" => {
                opaque_sequences.extend(nested_sequence_names(child));
                let (payload, marks) = field_payload(child, style_formatting, styles, source);
                let marks: Vec<Mark> = marks
                    .into_iter()
                    .chain(extra_marks.iter().cloned())
                    .chain(std::iter::once(link.clone()))
                    .collect();
                units.push(embed_unit("field", payload, &marks, 1));
            }
            "mathEquation" => {
                let marks: Vec<Mark> = extra_marks
                    .iter()
                    .cloned()
                    .chain(std::iter::once(link.clone()))
                    .collect();
                units.push(embed_unit("math", math_payload(child), &marks, 1));
            }
            "inlineSdt"
                if extra_marks
                    .iter()
                    .any(|mark| matches!(mark.name.as_str(), "insertion" | "deletion"))
                    || has_tracked_control(child, false, false) =>
            {
                let marks: Vec<Mark> = extra_marks
                    .iter()
                    .cloned()
                    .chain(std::iter::once(link.clone()))
                    .collect();
                units.push(embed_unit(
                    "sdt",
                    sdt_payload(child, style_formatting, styles, source, opaque_sequences),
                    &marks,
                    2,
                ));
            }
            _ => {}
        }
    }
    units
}

fn field_to_units(
    value: &Value,
    style_formatting: Option<&Value>,
    styles: &StyleResolver,
    source: &BTreeMap<String, String>,
    projection_id: usize,
    opaque_sequences: &mut Vec<String>,
) -> Vec<InlineUnit> {
    if numeric_field_instruction(string(field(Some(value), "instruction")).unwrap_or_default())
        || string(field(Some(value), "type")) != Some("complexField")
    {
        opaque_sequences.extend(nested_sequence_names(value));
        let (payload, marks) = field_payload(value, style_formatting, styles, source);
        return vec![embed_unit("field", payload, &marks, 1)];
    }
    let result = structured_field_result(value).unwrap_or(&[]);
    let code = array(field(field(Some(value), "structuredCode"), "inline"));
    let entry_runs = unlinked_toc_entry_runs(value).map_or(0, |runs| runs.len());
    let projected_children = code
        .iter()
        .enumerate()
        .map(|(index, child)| (-(index as isize) - 1, child))
        .chain(
            result
                .iter()
                .enumerate()
                .map(|(index, child)| (index as isize, child)),
        );
    let mut units = Vec::new();
    let mut children = Vec::new();
    for (index, child) in projected_children {
        let mut projected = match string(field(Some(child), "type")) {
            Some("run") if index >= 0 && (index as usize) < entry_runs => {
                run_to_units(child, style_formatting, styles, &[], source)
            }
            Some("hyperlink") => {
                opaque_sequences.extend(hyperlink_sequence_names(child));
                hyperlink_to_units(
                    child,
                    style_formatting,
                    styles,
                    &[],
                    source,
                    opaque_sequences,
                )
            }
            Some("simpleField") => {
                opaque_sequences.extend(nested_sequence_names(child));
                let (payload, marks) = field_payload(child, style_formatting, styles, source);
                vec![embed_unit("field", payload, &marks, 1)]
            }
            _ => continue,
        };
        let items: Vec<Value> = projected.iter().map(|unit| match &unit.content {
            UnitContent::Text(text) => json!({"kind":"text", "text":text, "attributes":unit.attrs}),
            UnitContent::Embed {kind, payload} => json!({"kind":"embed", "embedKind":kind, "payload":payload, "attributes":unit.attrs}),
        }).collect();
        children.push(json!({"index":index, "items":items}));
        for unit in &mut projected {
            unit.attrs.insert(
                "fieldResult".to_owned(),
                json!({"id":projection_id, "index":index}),
            );
        }
        units.extend(projected);
    }
    let sequence_owner = string(field(Some(value), "instruction"))
        .and_then(docx_layout::sequence_fields::sequence_name)
        .is_some();
    if children.is_empty() || sequence_owner {
        opaque_sequences.extend(nested_sequence_names(value));
    } else {
        let mut visible = value.clone();
        visible["fieldResult"] = Value::Array(
            result
                .iter()
                .filter(|child| string(field(Some(child), "type")) == Some("run"))
                .cloned()
                .collect(),
        );
        opaque_sequences.extend(nested_sequence_names(&visible));
    }
    let (mut payload, marks) = field_payload_with_projection(
        value,
        style_formatting,
        styles,
        source,
        !children.is_empty(),
    );
    if !children.is_empty() {
        payload.insert(
            "resultProjection".to_owned(),
            json!({"id":projection_id, "children":children}),
        );
    }
    if ["structuredCode", "structuredResult"]
        .iter()
        .any(|key| matches!(part_block_count(value, key), Some(Some(_))))
    {
        let projection = if entry_runs > 0 {
            "unlinkedToc"
        } else {
            "standard"
        };
        payload.insert("spanningFieldProjection".to_owned(), json!(projection));
    }
    units.push(embed_unit("field", payload, &marks, 1));
    units
}

fn tracked_mark(info: &Value, kind: &str, is_move_pair: bool) -> Mark {
    mark(
        kind,
        ordered_object([
            ("revisionId", nullish(field(Some(info), "id"))),
            ("author", nullish(field(Some(info), "author"))),
            ("date", nullish(field(Some(info), "date"))),
            ("isMovePair", Value::Bool(is_move_pair)),
        ]),
    )
}

fn tracked_to_units(
    content: &Value,
    style_formatting: Option<&Value>,
    styles: &StyleResolver,
    source: &BTreeMap<String, String>,
    opaque_sequences: &mut Vec<String>,
) -> Vec<InlineUnit> {
    tracked_to_units_in_control(
        content,
        style_formatting,
        styles,
        source,
        opaque_sequences,
        false,
    )
}

fn tracked_to_units_in_control(
    content: &Value,
    style_formatting: Option<&Value>,
    styles: &StyleResolver,
    source: &BTreeMap<String, String>,
    opaque_sequences: &mut Vec<String>,
    in_control: bool,
) -> Vec<InlineUnit> {
    let content_type = string(field(Some(content), "type")).unwrap_or_default();
    let kind = if matches!(content_type, "insertion" | "moveTo") {
        "insertion"
    } else {
        "deletion"
    };
    let marker = tracked_mark(
        field(Some(content), "info").unwrap_or(&Value::Null),
        kind,
        matches!(content_type, "moveFrom" | "moveTo"),
    );
    let mut units = Vec::new();
    for child in array(field(Some(content), "content")) {
        if string(field(Some(child), "type")) == Some("run") {
            units.extend(run_to_units(
                child,
                style_formatting,
                styles,
                std::slice::from_ref(&marker),
                source,
            ));
        } else if string(field(Some(child), "type")) == Some("hyperlink") {
            if content_type != "deletion" {
                opaque_sequences.extend(hyperlink_sequence_names(child));
            }
            let linked = hyperlink_to_units(
                child,
                style_formatting,
                styles,
                std::slice::from_ref(&marker),
                source,
                opaque_sequences,
            );
            units.extend(linked);
        } else if in_control
            || matches!(
                string(field(Some(child), "type")),
                Some("simpleField" | "complexField")
            )
            || string(field(Some(child), "type")) == Some("inlineSdt")
            || has_tracked_control(child, false, true)
        {
            let inherited = marks_to_attrs(std::slice::from_ref(&marker));
            for mut unit in inline_container_units(
                child,
                style_formatting,
                styles,
                source,
                opaque_sequences,
                in_control,
            ) {
                let mut attrs = inherited.clone();
                attrs.extend(unit.attrs);
                unit.attrs = attrs;
                if !unit.marks.iter().any(|mark| mark.name == marker.name) {
                    unit.marks.push(marker.clone());
                }
                units.push(unit);
            }
        }
    }
    units
}

fn inline_container_units(
    child: &Value,
    style_formatting: Option<&Value>,
    styles: &StyleResolver,
    source: &BTreeMap<String, String>,
    opaque_sequences: &mut Vec<String>,
    in_control: bool,
) -> Vec<InlineUnit> {
    match string(field(Some(child), "type")).unwrap_or_default() {
        "run" => run_to_units(child, style_formatting, styles, &[], source),
        "hyperlink" => {
            opaque_sequences.extend(hyperlink_sequence_names(child));
            hyperlink_to_units(
                child,
                style_formatting,
                styles,
                &[],
                source,
                opaque_sequences,
            )
        }
        "simpleField" | "complexField" => {
            opaque_sequences.extend(nested_sequence_names(child));
            let (payload, marks) = field_payload(child, style_formatting, styles, source);
            vec![embed_unit("field", payload, &marks, 1)]
        }
        "inlineSdt" => vec![embed_unit(
            "sdt",
            sdt_payload(child, style_formatting, styles, source, opaque_sequences),
            &[],
            2,
        )],
        "mathEquation" => vec![embed_unit("math", math_payload(child), &[], 1)],
        "insertion" | "deletion" | "moveFrom" | "moveTo" => tracked_to_units_in_control(
            child,
            style_formatting,
            styles,
            source,
            opaque_sequences,
            in_control,
        ),
        _ => Vec::new(),
    }
}

fn sdt_properties_attrs(properties: &Value, source: &BTreeMap<String, String>) -> JsonObject {
    map_from_value(json!({
        "sdtType": nullish(field(Some(properties), "sdtType")),
        "id": nullish(field(Some(properties), "id")),
        "alias": nullish(field(Some(properties), "alias")),
        "tag": nullish(field(Some(properties), "tag")),
        "lock": nullish(field(Some(properties), "lock")),
        "placeholder": nullish(field(Some(properties), "placeholder")),
        "showingPlaceholder": boolean(field(Some(properties), "showingPlaceholder")).unwrap_or(false),
        "dateFormat": nullish(field(Some(properties), "dateFormat")),
        "listItems": field(Some(properties), "listItems").map(|value| source_json(value, source)),
        "checked": nullish(field(Some(properties), "checked")),
        "dataBinding": field(Some(properties), "dataBinding").map(|value| source_json(value, source)),
        "multiLine": nullish(field(Some(properties), "multiLine")),
        "rawPropertiesXml": nullish(field(Some(properties), "rawPropertiesXml")),
        "rawEndPropertiesXml": nullish(field(Some(properties), "rawEndPropertiesXml"))
    }))
}

fn sdt_payload(
    sdt: &Value,
    style_formatting: Option<&Value>,
    styles: &StyleResolver,
    source: &BTreeMap<String, String>,
    opaque_sequences: &mut Vec<String>,
) -> JsonObject {
    let mut content = Vec::new();
    let append = |content: &mut Vec<Value>, unit: InlineUnit| match unit.content {
        UnitContent::Text(text) if text == "\t" => {
            content.push(json!({ "kind": "tab", "attrs": value_from_map(&unit.attrs) }));
        }
        UnitContent::Text(text) => {
            if let Some(previous) = content.last_mut()
                && string(field(Some(&*previous), "kind")) == Some("text")
                && field(Some(&*previous), "attrs") == Some(&value_from_map(&unit.attrs))
            {
                let previous_text = previous
                    .as_object_mut()
                    .and_then(|value| value.get_mut("text"))
                    .and_then(|value| value.as_str())
                    .unwrap_or_default()
                    .to_owned();
                previous.as_object_mut().unwrap().insert(
                    "text".to_owned(),
                    Value::String(format!("{previous_text}{text}")),
                );
            } else {
                content.push(json!({
                    "kind": "text",
                    "text": text,
                    "attrs": value_from_map(&unit.attrs)
                }));
            }
        }
        UnitContent::Embed { kind, payload } => {
            content.push(json!({
                "kind": kind,
                "payload": value_from_map(&payload),
                "attrs": value_from_map(&unit.attrs)
            }));
        }
    };
    for child in array(field(Some(sdt), "content")) {
        match string(field(Some(child), "type")).unwrap_or_default() {
            "run" => {
                for unit in run_to_units(child, style_formatting, styles, &[], source) {
                    append(&mut content, unit);
                }
            }
            "hyperlink" => {
                opaque_sequences.extend(hyperlink_sequence_names(child));
                for unit in hyperlink_to_units(
                    child,
                    style_formatting,
                    styles,
                    &[],
                    source,
                    opaque_sequences,
                ) {
                    append(&mut content, unit);
                }
            }
            "simpleField" | "complexField" => {
                opaque_sequences.extend(nested_sequence_names(child));
                let (payload, marks) = field_payload(child, style_formatting, styles, source);
                append(&mut content, embed_unit("field", payload, &marks, 1));
            }
            "inlineSdt" => append(
                &mut content,
                embed_unit(
                    "sdt",
                    sdt_payload(child, style_formatting, styles, source, opaque_sequences),
                    &[],
                    1,
                ),
            ),
            "mathEquation" => append(
                &mut content,
                embed_unit("math", math_payload(child), &[], 1),
            ),
            "insertion" | "deletion" | "moveFrom" | "moveTo" => {
                for unit in tracked_to_units_in_control(
                    child,
                    style_formatting,
                    styles,
                    source,
                    opaque_sequences,
                    true,
                ) {
                    append(&mut content, unit);
                }
            }
            _ => {}
        }
    }
    let properties = field(Some(sdt), "properties").unwrap_or(&Value::Null);
    let mut result = sdt_properties_attrs(properties, source);
    result.insert(
        "propertiesJson".to_owned(),
        Value::String(source_json(properties, source)),
    );
    result.insert("content".to_owned(), Value::Array(content));
    result
}

fn paragraph_style_formatting(
    paragraph: &Value,
    styles: &StyleResolver,
    extra: Option<&Value>,
) -> Option<Arc<Value>> {
    let style_id = string(field(field(Some(paragraph), "formatting"), "styleId"));
    let style = styles
        .enabled
        .then(|| styles.resolve_paragraph_style(style_id).run.clone())
        .flatten();
    if object(extra).is_none() {
        return style;
    }
    merge_text_formatting(style.as_deref(), extra).map(Arc::new)
}

/// Note number marks carry no story unit, so the run boundary cache is the only
/// place a saved paragraph can learn they were there.
fn note_ref_mark_types(run: &Value) -> Vec<Value> {
    array(field(Some(run), "content"))
        .iter()
        .filter_map(
            |content| match string(field(Some(content), "type")).unwrap_or_default() {
                "footnoteRefMark" => Some(Value::String("footnote".to_owned())),
                "endnoteRefMark" => Some(Value::String("endnote".to_owned())),
                _ => None,
            },
        )
        .collect()
}

fn units_text(units: &[InlineUnit]) -> String {
    units
        .iter()
        .map(|unit| match &unit.content {
            UnitContent::Text(text) => text.clone(),
            UnitContent::Embed { payload, .. } => payload
                .get("footnoteRefId")
                .or_else(|| payload.get("endnoteRefId"))
                .map(js_string)
                .unwrap_or_default(),
        })
        .collect()
}

fn unit_story_text(unit: &InlineUnit) -> &str {
    match &unit.content {
        UnitContent::Text(text) => text,
        UnitContent::Embed { .. } => "\u{fffc}",
    }
}

/// `w:br w:type="page"|"column"`, which the story carries as a block embed
/// beside the paragraph instead of as an inline unit.
fn flow_break_type(content: &Value) -> Option<&'static str> {
    if string(field(Some(content), "type")) != Some("break") {
        return None;
    }
    match string(field(Some(content), "breakType")) {
        Some("page") => Some("page"),
        Some("column") => Some("column"),
        _ => None,
    }
}

/// Where a run's flow breaks sit in its text. They occupy no story unit, so
/// the save projection rebuilds them from these offsets.
fn flow_break_offsets(run: &Value, source: &BTreeMap<String, String>) -> Vec<Value> {
    let contents = array(field(Some(run), "content"));
    if !contents.iter().any(|item| flow_break_type(item).is_some()) {
        return Vec::new();
    }
    let mut breaks = Vec::new();
    let mut offset = 0usize;
    for content in contents {
        if let Some(kind) = flow_break_type(content) {
            breaks.push(json!({ "offset": offset, "type": kind }));
            continue;
        }
        offset += units_text(&run_content_to_units(content, &[], source))
            .encode_utf16()
            .count();
    }
    breaks
}

fn run_boundary(
    run: &Value,
    units: &[InlineUnit],
    source: &BTreeMap<String, String>,
) -> Option<Value> {
    if units
        .iter()
        .any(|unit| matches!(&unit.content, UnitContent::Embed { kind, .. } if kind != "noteRef"))
    {
        return None;
    }
    let keys: Vec<_> = units.iter().map(|unit| marks_key(&unit.marks)).collect();
    if keys
        .first()
        .is_some_and(|first| keys.iter().any(|key| key != first))
    {
        return None;
    }
    let note_marks = note_ref_mark_types(run);
    let breaks = flow_break_offsets(run, source);
    let mut boundary = Map::new();
    let text = units_text(units);
    let story_text: String = units.iter().map(unit_story_text).collect();
    if story_text != text {
        boundary.insert("storyText".to_owned(), Value::String(story_text));
    }
    boundary.insert("text".to_owned(), Value::String(text));
    if !note_marks.is_empty() {
        boundary.insert("noteMarks".to_owned(), Value::Array(note_marks));
    }
    if !breaks.is_empty() {
        boundary.insert("breaks".to_owned(), Value::Array(breaks));
    }
    if let Some(key) = keys.first() {
        boundary.insert("marksKey".to_owned(), Value::String(key.clone()));
    }
    if let Some(formatting) = field(Some(run), "formatting") {
        boundary.insert("formatting".to_owned(), formatting.clone());
    }
    if let Some(changes) = field(Some(run), "propertyChanges") {
        boundary.insert("propertyChanges".to_owned(), changes.clone());
    }
    Some(Value::Object(boundary))
}

fn resolved_text_formatting(formatting: Option<&Value>, styles: &StyleResolver) -> Option<Value> {
    let style = formatting
        .and_then(|formatting| string(field(Some(formatting), "styleId")))
        .and_then(|style_id| styles.resolve_run_style(Some(style_id)));
    merge_text_formatting(style.as_deref(), formatting)
}

/// The list attributes seeding stores for a paragraph whose `listRendering` is `list`; an
/// attribute the rendering gives no value is left out.
fn list_rendering_attrs(list: Option<&Value>) -> JsonObject {
    let mut attrs = JsonObject::new();
    for (key, value) in [
        ("listNumFmt", field(list, "numFmt")),
        ("listIsBullet", field(list, "isBullet")),
        ("listMarker", field(list, "marker")),
        (
            "listMarkerHidden",
            field(list, "markerHidden").filter(|value| truthy(Some(value))),
        ),
        ("listMarkerBold", field(list, "markerBold")),
        ("listMarkerItalic", field(list, "markerItalic")),
        ("listMarkerColor", field(list, "markerColor")),
        (
            "listLevelNumFmts",
            field(list, "levelNumFmts").filter(|value| truthy(Some(value))),
        ),
        ("listAbstractNumId", field(list, "abstractNumId")),
        ("listStartOverride", field(list, "startOverride")),
    ] {
        if let Some(value) = value.filter(|value| !value.is_null()) {
            attrs.insert(key.to_owned(), drop_nulls(value.clone()));
        }
    }
    for (key, value) in [
        (
            "listMarkerFontFamily",
            string(field(list, "markerFontFamily")).filter(|value| !value.is_empty()),
        ),
        (
            "listMarkerSuffix",
            string(field(list, "markerSuffix")).filter(|value| !value.is_empty()),
        ),
    ] {
        if let Some(value) = value {
            attrs.insert(key.to_owned(), Value::String(value.to_owned()));
        }
    }
    if let Some(size) = number(field(list, "markerFontSize")).filter(|value| *value != 0.0) {
        attrs.insert("listMarkerFontSize".to_owned(), json!(size));
    }
    attrs
}

/// The list attributes seeding stores for a paragraph whose list renders as `rendering`, its
/// bullet shown as parsing shows it; `None` when an attribute does not convert.
pub(crate) fn rendered_list_attrs(
    mut rendering: docx_parse::ListRendering,
) -> Option<BTreeMap<String, Any>> {
    if rendering.is_bullet {
        rendering.marker = crate::paragraph_facts::shown_bullet(
            &rendering.marker,
            rendering.marker_font_family.as_deref(),
        );
    }
    let list = serde_json::to_value(rendering).ok()?;
    list_rendering_attrs(Some(&list))
        .into_iter()
        .map(|(key, value)| Some((key, any_from_value(value).ok()?)))
        .collect()
}

fn paragraph_attrs(
    paragraph: &Value,
    styles: &StyleResolver,
    units: &[InlineUnit],
    unit_counts: &[usize],
    run_boundaries: Option<Vec<Value>>,
) -> JsonObject {
    let formatting = field(Some(paragraph), "formatting");
    let style_id = string(field(formatting, "styleId"));
    let list = field(Some(paragraph), "listRendering");
    let num_id = number(field(field(formatting, "numPr"), "numId"));
    let cancels_style_indents = num_id == Some(0.0)
        && field(formatting, "numPrFromStyle").is_none_or(Value::is_null)
        && style_id
            .filter(|id| !id.is_empty())
            .and_then(|id| styles.style(id))
            .is_some_and(|style| string(field(Some(style), "type")) == Some("paragraph"));
    let list_indent = if cancels_style_indents { None } else { list };
    let direct_value = field(formatting, "indentFirstLine");
    let direct_nonzero = direct_value.filter(|value| number(Some(value)) != Some(0.0));
    let list_value = field(list_indent, "indentFirstLine");
    let (selected_first, selected_hanging) = if let Some(value) = direct_nonzero {
        (Some(value), field(formatting, "hangingIndent"))
    } else if let Some(value) = list_value {
        (Some(value), field(list_indent, "hangingIndent"))
    } else if let Some(value) = direct_value {
        (Some(value), field(formatting, "hangingIndent"))
    } else {
        (None, None)
    };
    let mut attrs = list_rendering_attrs(list);
    for (key, value) in [
        ("paraId", field(Some(paragraph), "paraId")),
        ("textId", field(Some(paragraph), "textId")),
        ("numPr", field(formatting, "numPr")),
        ("numPrFromStyle", field(formatting, "numPrFromStyle")),
        ("_originalFormatting", formatting),
        ("cnfStyle", field(formatting, "cnfStyle")),
    ] {
        if let Some(value) = value.filter(|value| !value.is_null()) {
            attrs.insert(key.to_owned(), drop_nulls(value.clone()));
        }
    }
    if let Some(style_id) = style_id {
        attrs.insert("styleId".to_owned(), Value::String(style_id.to_owned()));
    }
    if styles.enabled {
        let style = styles.resolve_paragraph_style(style_id);
        let style_ppr_ref = style.paragraph.as_ref();
        for key in STYLE_FALLBACK_KEYS {
            attrs.insert(
                key.to_owned(),
                field(formatting, key)
                    .or_else(|| field(style_ppr_ref, key))
                    .cloned()
                    .unwrap_or(Value::Null),
            );
        }
        attrs.insert(
            "spacingExplicit".to_owned(),
            truthy(field(formatting, "spacingExplicit"))
                .then(|| field(formatting, "spacingExplicit").cloned())
                .flatten()
                .unwrap_or(Value::Null),
        );
        let numbering_removed = num_id == Some(0.0)
            && field(style_ppr_ref, "numPr").is_some()
            && number(field(field(style_ppr_ref, "numPr"), "numId")) != Some(0.0);
        let paragraph_style = if cancels_style_indents {
            style_id.and_then(|id| styles.style(id))
        } else {
            None
        };
        let style_indents = field(paragraph_style, "pPr");
        let zero = Value::from(0);
        let inherited_left = if number(field(style_indents, "indentLeft")).is_some() {
            Some(&zero)
        } else {
            field(style_ppr_ref, "indentLeft")
        };
        let cancels_first = number(field(style_indents, "indentFirstLine")).is_some();
        let (inherited_first, inherited_hanging) = if cancels_first {
            (Some(&zero), None)
        } else if numbering_removed {
            (None, None)
        } else {
            (
                field(style_ppr_ref, "indentFirstLine"),
                field(style_ppr_ref, "hangingIndent"),
            )
        };
        attrs.insert(
            "indentLeft".to_owned(),
            field(formatting, "indentLeft")
                .or_else(|| field(list_indent, "indentLeft"))
                .or(inherited_left)
                .cloned()
                .unwrap_or(Value::Null),
        );
        attrs.insert(
            "indentFirstLine".to_owned(),
            selected_first
                .or(inherited_first)
                .cloned()
                .unwrap_or(Value::Null),
        );
        attrs.insert(
            "hangingIndent".to_owned(),
            if selected_first.is_some() {
                selected_hanging
            } else {
                inherited_hanging
            }
            .cloned()
            .unwrap_or(Value::Bool(false)),
        );
        let direct = resolved_text_formatting(field(formatting, "runProperties"), styles);
        attrs.insert(
            "defaultTextFormatting".to_owned(),
            merge_text_formatting(style.default_run.as_deref(), direct.as_ref())
                .unwrap_or(Value::Null),
        );
        if field(formatting, "numPr").is_none()
            && field(style_ppr_ref, "numPr").is_some()
            && number(field(field(style_ppr_ref, "numPr"), "numId")) != Some(0.0)
        {
            let num_pr = field(style_ppr_ref, "numPr").unwrap().clone();
            attrs.insert("numPr".to_owned(), num_pr.clone());
            attrs.insert("numPrFromStyle".to_owned(), num_pr);
        }
    } else {
        for key in [
            "alignment",
            "spaceBefore",
            "spaceAfter",
            "spaceBeforeLines",
            "spaceAfterLines",
            "beforeAutospacing",
            "afterAutospacing",
            "lineSpacing",
            "lineSpacingRule",
            "indentRight",
            "borders",
            "shading",
            "tabs",
            "pageBreakBefore",
            "keepNext",
            "keepLines",
            "widowControl",
            "snapToGrid",
            "autoSpaceDE",
            "autoSpaceDN",
            "adjustRightInd",
            "outlineLevel",
            "bidi",
        ] {
            attrs.insert(
                key.to_owned(),
                field(formatting, key).cloned().unwrap_or(Value::Null),
            );
        }
        attrs.insert(
            "spacingExplicit".to_owned(),
            truthy(field(formatting, "spacingExplicit"))
                .then(|| field(formatting, "spacingExplicit").cloned())
                .flatten()
                .unwrap_or(Value::Null),
        );
        attrs.insert(
            "indentLeft".to_owned(),
            field(formatting, "indentLeft")
                .or_else(|| field(list_indent, "indentLeft"))
                .cloned()
                .unwrap_or(Value::Null),
        );
        attrs.insert(
            "indentFirstLine".to_owned(),
            selected_first.cloned().unwrap_or(Value::Null),
        );
        attrs.insert(
            "hangingIndent".to_owned(),
            selected_hanging.cloned().unwrap_or(Value::Bool(false)),
        );
        attrs.insert(
            "defaultTextFormatting".to_owned(),
            field(formatting, "runProperties")
                .cloned()
                .unwrap_or(Value::Null),
        );
    }
    if field(formatting, "frame").is_some_and(|frame| !frame.is_null())
        || (styles.enabled
            && field(
                styles.resolve_paragraph_style(style_id).paragraph.as_ref(),
                "frame",
            )
            .is_some_and(|frame| !frame.is_null()))
    {
        attrs.insert("hasSourceContent".to_owned(), Value::Bool(true));
    }
    if let Some(section) = field(Some(paragraph), "sectionProperties") {
        attrs.insert("_sectionProperties".to_owned(), section.clone());
        if let Some(start @ ("nextPage" | "continuous" | "oddPage" | "evenPage" | "nextColumn")) =
            string(field(Some(section), "sectionStart"))
        {
            attrs.insert(
                "sectionBreakType".to_owned(),
                Value::String(start.to_owned()),
            );
        }
    }
    if truthy(field(Some(paragraph), "renderedPageBreakBefore")) {
        attrs.insert("renderedPageBreakBefore".to_owned(), Value::Bool(true));
    }
    if paragraph_starts_with_page_break(paragraph) {
        attrs.insert("pageBreakBeforeRun".to_owned(), Value::Bool(true));
    }
    for (source, target) in [("pPrIns", "pPrIns"), ("pPrDel", "pPrDel")] {
        if let Some(info) = field(Some(paragraph), source) {
            attrs.insert(
                target.to_owned(),
                json!({
                    "revisionId": nullish(field(Some(info), "id")),
                    "author": nullish(field(Some(info), "author")),
                    "date": nullish(field(Some(info), "date"))
                }),
            );
        }
    }
    if !array(field(Some(paragraph), "propertyChanges")).is_empty() {
        attrs.insert(
            "pPrChange".to_owned(),
            field(Some(paragraph), "propertyChanges").unwrap().clone(),
        );
    }
    let mut bookmarks = Vec::new();
    let mut unit_index = 0usize;
    let mut pm_offset = 0u32;
    for (content_index, content) in array(field(Some(paragraph), "content")).iter().enumerate() {
        match string(field(Some(content), "type")).unwrap_or_default() {
            "bookmarkStart" => {
                let mut bookmark = json!({
                    "id": nullish(field(Some(content), "id")),
                    "name": nullish(field(Some(content), "name")),
                    "kind": "start",
                    "offset": pm_offset
                });
                for key in ["colFirst", "colLast"] {
                    if let Some(value) = field(Some(content), key) {
                        bookmark
                            .as_object_mut()
                            .unwrap()
                            .insert(key.to_owned(), value.clone());
                    }
                }
                bookmarks.push(bookmark);
            }
            "bookmarkEnd" => bookmarks.push(json!({
                "id": nullish(field(Some(content), "id")),
                "kind": "end",
                "offset": pm_offset
            })),
            _ => {
                for _ in 0..unit_counts.get(content_index).copied().unwrap_or_default() {
                    pm_offset += units.get(unit_index).map(|unit| unit.pm_size).unwrap_or(0);
                    unit_index += 1;
                }
            }
        }
    }
    if !bookmarks.is_empty() {
        attrs.insert("bookmarks".to_owned(), Value::Array(bookmarks));
    }
    if let Some(boundaries) = run_boundaries.filter(|boundaries| !boundaries.is_empty()) {
        attrs.insert(
            "_originalRunBoundaries".to_owned(),
            Value::Array(boundaries),
        );
    }
    attrs
}

fn para_attrs_to_ppr(attrs: JsonObject) -> JsonObject {
    attrs
        .into_iter()
        .filter(|(key, value)| {
            ![
                "paraId",
                "textId",
                "renderedPageBreakBefore",
                "numPrFromStyle",
            ]
            .contains(&key.as_str())
                && !value.is_null()
        })
        .map(|(key, value)| {
            (
                match key.as_str() {
                    "styleId" => "pStyle".to_owned(),
                    "_sectionProperties" => "sectPr".to_owned(),
                    _ => key,
                },
                drop_nulls(value),
            )
        })
        .collect()
}

/// A paragraph content node seeding leaves out, before the unit at `unit`.
struct Omitted {
    unit: usize,
    element: String,
    /// Inside the content control whose embed is the unit at `unit`.
    in_control: bool,
}

/// Where a paragraph's page or column break sits in the source.
#[derive(Clone, Copy, Eq, PartialEq)]
enum BreakPlace {
    Paragraph,
    /// Inside the content control whose embed is the unit.
    Control,
    /// Inside a field, whose cached result carries it.
    Field,
}

/// A page or column break of a paragraph, listed in the order [`inline_tokens`] meets it.
struct FlowBreak {
    kind: BreakType,
    /// The index into the paragraph's units of the unit the break precedes.
    unit: usize,
    place: BreakPlace,
    revision: Option<Revision>,
    /// For a break inside a content control: its UTF-16 offset into the control's content,
    /// then into each nested control's.
    control_offset: Option<Vec<u32>>,
    /// The change of the unit beside it, where nobody can tell the two apart.
    neighbour: Option<Revision>,
}

fn break_kind(content: &Value) -> Option<BreakType> {
    match flow_break_type(content)? {
        "column" => Some(BreakType::Column),
        _ => Some(BreakType::Page),
    }
}

fn revision_text(info: Option<&Value>, key: &str) -> Option<String> {
    field(info, key).and_then(|value| match value {
        Value::String(value) if !value.is_empty() => Some(value.clone()),
        Value::Number(number) => Some(crate::structured::source::number_text(number)),
        _ => None,
    })
}

/// The change a stamp of the stream or of a paragraph mark stands for.
fn stamped_revision(stamp: Option<&Value>, deletion: bool) -> Option<Revision> {
    let stamp = Some(stamp.filter(|stamp| stamp.is_object())?);
    let kind = match (deletion, truthy(field(stamp, "isMovePair"))) {
        (false, false) => RevisionKind::Insertion,
        (false, true) => RevisionKind::MoveTo,
        (true, false) => RevisionKind::Deletion,
        (true, true) => RevisionKind::MoveFrom,
    };
    Some(Revision {
        kind,
        id: revision_text(stamp, "id").or_else(|| revision_text(stamp, "revisionId")),
        author: revision_text(stamp, "author"),
        date: revision_text(stamp, "date"),
    })
}

/// The change of the unit in front of `found` or behind it, which can be the paragraph mark, when
/// it has the kind, author and time of the break's: Word cuts one change into several.
fn neighbour_change(
    found: &FlowBreak,
    units: &[InlineUnit],
    mark: &JsonObject,
) -> Option<Revision> {
    let revision = found.revision.as_ref()?;
    if found.place != BreakPlace::Paragraph || revision.date.is_none() {
        return None;
    }
    let deletion = matches!(
        revision.kind,
        RevisionKind::Deletion | RevisionKind::MoveFrom
    );
    let (unit_key, mark_key) = if deletion {
        ("del", "pPrDel")
    } else {
        ("ins", "pPrIns")
    };
    let of_one = |stamp: Option<&Value>| {
        stamped_revision(stamp, deletion).filter(|other| {
            other.kind == revision.kind
                && other.author == revision.author
                && other.date == revision.date
        })
    };
    let before = found.unit.checked_sub(1).and_then(|unit| units.get(unit));
    of_one(before.and_then(|unit| unit.attrs.get(unit_key))).or_else(|| {
        of_one(match units.get(found.unit) {
            Some(unit) => unit.attrs.get(unit_key),
            None => mark.get(mark_key),
        })
    })
}

/// The stamps `key` in the content of an inline control and of the controls in it.
fn control_stamps<'a>(content: Option<&'a Value>, key: &str, output: &mut Vec<&'a Value>) {
    for child in array(content) {
        output.extend(field(field(Some(child), "attrs"), key));
        control_stamps(field(field(Some(child), "payload"), "content"), key, output);
    }
}

/// Settles which change each tracked break stays or goes with: its own where the story shows more
/// of it, and its neighbour's where no story does, so that nobody could decide it.
fn settle_break_changes(context: &mut LoweringContext) {
    let own = |record: &InlineRecord| match &record.content {
        InlineSource::Break {
            revision: Some(revision),
            ..
        } if !record.in_control => Some(revision.clone()),
        _ => None,
    };
    let key = |revision: Revision| {
        let moved = matches!(revision.kind, RevisionKind::MoveTo | RevisionKind::MoveFrom);
        let deletion = matches!(
            revision.kind,
            RevisionKind::Deletion | RevisionKind::MoveFrom
        );
        (deletion, moved, revision.id, revision.author, revision.date)
    };
    let records = &mut context.provenance.inline;
    if !records.iter().any(|record| own(record).is_some()) {
        return;
    }
    let mut shown: HashMap<_, HashSet<&str>> = HashMap::new();
    for plan in &context.plans {
        for unit in &plan.units {
            let payload = |name: &str| match &unit.content {
                UnitContent::Embed { kind, payload } if kind == name => Some(payload),
                _ => None,
            };
            let mark = payload("pilcrow");
            let content = payload("sdt").and_then(|payload| payload.get("content"));
            for (unit_key, mark_key, deletion) in
                [("ins", "pPrIns", false), ("del", "pPrDel", true)]
            {
                let mut stamps = Vec::new();
                stamps.extend(unit.attrs.get(unit_key));
                stamps.extend(mark.and_then(|mark| mark.get(mark_key)));
                control_stamps(content, unit_key, &mut stamps);
                for revision in stamps
                    .into_iter()
                    .filter_map(|stamp| stamped_revision(Some(stamp), deletion))
                {
                    let stories = shown.entry(key(revision)).or_default();
                    stories.insert(plan.story_id.as_str());
                }
            }
        }
    }
    for record in records {
        let Some(revision) = own(record) else {
            continue;
        };
        if let Some(stories) = shown.get(&key(revision.clone())) {
            let here = stories.contains(record.pin.story.as_str());
            record.follows = here.then_some(revision);
        }
    }
}

fn tracked_revision(content: &Value) -> Revision {
    let info = field(Some(content), "info");
    let text = |key: &str| revision_text(info, key);
    Revision {
        kind: match string(field(Some(content), "type")).unwrap_or_default() {
            "insertion" => RevisionKind::Insertion,
            "moveTo" => RevisionKind::MoveTo,
            "moveFrom" => RevisionKind::MoveFrom,
            _ => RevisionKind::Deletion,
        },
        id: text("id"),
        author: text("author"),
        date: text("date"),
    }
}

/// The breaks of one run's content, placed after the units before them.
fn run_breaks(
    run: &Value,
    start: usize,
    place: BreakPlace,
    revision: Option<&Revision>,
    output: &mut Vec<FlowBreak>,
) -> usize {
    let mut offset = 0;
    for content in array(field(Some(run), "content")) {
        match break_kind(content) {
            Some(kind) => output.push(FlowBreak {
                kind,
                unit: start + offset,
                place,
                revision: revision.cloned(),
                control_offset: None,
                neighbour: None,
            }),
            None => offset += run_content_unit_count(content),
        }
    }
    offset
}

fn units_width(units: &[InlineUnit]) -> u32 {
    units.iter().map(unit_width).sum()
}

/// Where each break inside an inline content control sits in the control's frozen content, in
/// [`inline_tokens`] order: UTF-16 offsets that count tabs and embeds as one, as
/// [`sdt_payload`] lowers the content, followed by the offsets into each nested control. Also
/// how many breaks [`inline_tokens`] finds in the control, read in the same single pass.
fn control_break_offsets(
    sdt: &Value,
    styles: &StyleResolver,
    source: &BTreeMap<String, String>,
) -> (Vec<Vec<u32>>, usize) {
    let mut offsets = Vec::new();
    let mut count = 0usize;
    let mut offset = 0u32;
    let run = |run: &Value, mut at: u32, offsets: &mut Vec<Vec<u32>>| {
        for item in array(field(Some(run), "content")) {
            match break_kind(item) {
                Some(_) => offsets.push(vec![at]),
                None => at += run_content_width(item),
            }
        }
        at
    };
    let in_change = matches!(
        string(field(Some(sdt), "type")),
        Some("insertion" | "deletion" | "moveFrom" | "moveTo")
    );
    let breaks_below = |node: &Value| {
        let mut tokens = Vec::new();
        inline_tokens(std::slice::from_ref(node), &mut tokens);
        tokens
            .iter()
            .filter(|token| matches!(**token, "pageBreak" | "columnBreak"))
            .count()
    };
    for child in array(field(Some(sdt), "content")) {
        let kind = string(field(Some(child), "type")).unwrap_or_default();
        let below = if kind == "inlineSdt" || (in_change && is_field(child)) {
            0
        } else {
            breaks_below(child)
        };
        count += below;
        match kind {
            "run" => offset = run(child, offset, &mut offsets),
            "hyperlink" => {
                let mut at = offset;
                let mut inner = array(field(Some(child), "children"));
                while let Some((first, rest)) = inner.split_first() {
                    if let Some(reference) = page_reference_runs(inner) {
                        at += 1;
                        inner = &inner[reference.count..];
                        continue;
                    }
                    if string(field(Some(first), "type")) == Some("run") {
                        at = run(first, at, &mut offsets);
                    }
                    inner = rest;
                }
                offset += units_width(&hyperlink_to_units(
                    child,
                    None,
                    styles,
                    &[],
                    source,
                    &mut Vec::new(),
                ));
            }
            "inlineSdt" => {
                let (nested, below) = control_break_offsets(child, styles, source);
                count += below;
                if nested.len() == below {
                    offsets.extend(
                        nested
                            .into_iter()
                            .map(|path| std::iter::once(offset).chain(path).collect::<Vec<u32>>()),
                    );
                } else {
                    offsets.extend(std::iter::repeat_n(vec![offset], below));
                }
                offset += 1;
            }
            "simpleField" | "complexField" | "mathEquation" => {
                offsets.extend(std::iter::repeat_n(vec![offset], below));
                offset += 1;
            }
            "insertion" | "deletion" | "moveFrom" | "moveTo" => {
                let (nested, _) = control_break_offsets(child, styles, source);
                offsets.extend(nested.into_iter().map(|mut path| {
                    if let Some(first) = path.first_mut() {
                        *first += offset;
                    }
                    path
                }));
                offset += units_width(&tracked_to_units_in_control(
                    child,
                    None,
                    styles,
                    source,
                    &mut Vec::new(),
                    true,
                ));
            }
            _ => {}
        }
    }
    (offsets, count)
}

/// The breaks of one paragraph content node, in [`inline_tokens`] order; `start` is the index of
/// the node's first unit. Breaks inside a control get their offsets into it when `positions`;
/// a control nested in another leaves that to the outermost.
fn content_breaks(
    content: &Value,
    start: usize,
    styles: &StyleResolver,
    source: &BTreeMap<String, String>,
    output: &mut Vec<FlowBreak>,
    positions: bool,
    in_control: bool,
) {
    let runs = |key: &str, output: &mut Vec<FlowBreak>| {
        let mut found = Vec::new();
        for child in array(field(Some(content), key)) {
            if string(field(Some(child), "type")) == Some("run") {
                run_breaks(child, start, BreakPlace::Field, None, &mut found);
            }
        }
        output.extend(found.into_iter().map(|found| FlowBreak {
            unit: start,
            ..found
        }));
    };
    match string(field(Some(content), "type")).unwrap_or_default() {
        "run" => {
            run_breaks(content, start, BreakPlace::Paragraph, None, output);
        }
        "hyperlink" => {
            let mut offset = 0;
            let mut children = array(field(Some(content), "children"));
            while let Some((child, rest)) = children.split_first() {
                if let Some(reference) = page_reference_runs(children) {
                    offset += 1;
                    children = &children[reference.count..];
                    continue;
                }
                if string(field(Some(child), "type")) == Some("run") {
                    offset +=
                        run_breaks(child, start + offset, BreakPlace::Paragraph, None, output);
                }
                children = rest;
            }
        }
        "simpleField" => runs("content", output),
        "complexField" => {
            runs("fieldCode", output);
            runs("fieldResult", output);
        }
        "inlineSdt" => {
            let mut nested = Vec::new();
            for child in array(field(Some(content), "content")) {
                content_breaks(child, start, styles, source, &mut nested, false, true);
            }
            let offsets = positions
                .then(|| control_break_offsets(content, styles, source).0)
                .filter(|offsets| offsets.len() == nested.len());
            output.extend(
                nested
                    .into_iter()
                    .enumerate()
                    .map(|(index, found)| FlowBreak {
                        unit: start,
                        place: if found.place == BreakPlace::Field {
                            BreakPlace::Field
                        } else {
                            BreakPlace::Control
                        },
                        control_offset: offsets.as_ref().map(|offsets| offsets[index].clone()),
                        ..found
                    }),
            );
        }
        "insertion" | "deletion" | "moveFrom" | "moveTo" => {
            let revision = tracked_revision(content);
            let mut offset = 0;
            for child in array(field(Some(content), "content")) {
                if string(field(Some(child), "type")) == Some("run") {
                    offset += run_breaks(
                        child,
                        start + offset,
                        BreakPlace::Paragraph,
                        Some(&revision),
                        output,
                    );
                } else if is_field(child) {
                    offset += 1;
                } else if in_control
                    || string(field(Some(child), "type")) == Some("inlineSdt")
                    || has_tracked_control(child, false, true)
                {
                    let first = output.len();
                    content_breaks(
                        child,
                        start + offset,
                        styles,
                        source,
                        output,
                        positions,
                        in_control,
                    );
                    for found in &mut output[first..] {
                        if found.revision.is_none() {
                            found.revision = Some(revision.clone());
                        }
                    }
                    offset += inline_container_units(
                        child,
                        None,
                        styles,
                        source,
                        &mut Vec::new(),
                        in_control,
                    )
                    .len();
                } else {
                    offset +=
                        hyperlink_to_units(child, None, styles, &[], source, &mut Vec::new()).len();
                }
            }
        }
        _ => {}
    }
}

/// The unmodelled source nodes inside one paragraph content node, in source order.
fn unmodelled_nodes(content: &Value, output: &mut Vec<String>) {
    let children = |key: &str| array(field(Some(content), key));
    match string(field(Some(content), "type")).unwrap_or_default() {
        "run" => {}
        "hyperlink" => {
            let nodes = field(Some(content), "structuredChildren")
                .or_else(|| field(Some(content), "children"));
            for child in array(nodes) {
                unmodelled_nodes(child, output);
            }
        }
        "insertion" | "deletion" | "moveFrom" | "moveTo" => {
            for child in children("content") {
                unmodelled_nodes(child, output);
            }
        }
        "simpleField" => {
            for child in children("content") {
                unmodelled_nodes(child, output);
            }
        }
        "complexField" => {
            for child in children("fieldResult") {
                unmodelled_nodes(child, output);
            }
        }
        "inlineSdt" => {
            for child in children("content") {
                match string(field(Some(child), "type")).unwrap_or_default() {
                    "run" | "hyperlink" | "simpleField" | "complexField" | "inlineSdt"
                    | "insertion" | "deletion" | "moveFrom" | "moveTo" => {
                        unmodelled_nodes(child, output)
                    }
                    "mathEquation" | "bookmarkStart" | "bookmarkEnd" | "commentRangeStart"
                    | "commentRangeEnd" => {}
                    "rawXml" => output.push(crate::structured::source::element_name(
                        string(field(Some(child), "xml")).unwrap_or_default(),
                    )),
                    other => output.push(other.to_owned()),
                }
            }
        }
        "rawXml" => output.push(crate::structured::source::element_name(
            string(field(Some(content), "xml")).unwrap_or_default(),
        )),
        _ => {}
    }
}

/// A paragraph's units and pilcrow properties, with the content seeding leaves out of them.
struct ParagraphUnits {
    units: Vec<InlineUnit>,
    unit_counts: Vec<usize>,
    comment_marks: Vec<CommentMark>,
    raw_marks: Vec<RawMark>,
    ppr: JsonObject,
    omitted: Vec<Omitted>,
    breaks: Vec<FlowBreak>,
    opaque_sequences: Vec<String>,
}

/// A kept inline element written without content, before the unit at `unit`.
struct RawMark {
    unit: usize,
    assoc: yrs::Assoc,
    xml: String,
}

pub(crate) fn kept_word_inline(xml: &str) -> bool {
    let xml = xml.trim_start();
    xml.starts_with("<w:")
        || xml.split([' ', '\n', '\r', '\t', '/', '>']).next() == Some("<mc:AlternateContent")
}

/// The side a kept inline element's anchor sticks to when it is written without content: the
/// unit before it for an element whose name ends in `End`, the unit after it otherwise. `None`
/// for an element holding content, which seeds as one embed.
fn raw_mark_assoc(xml: &str) -> Option<yrs::Assoc> {
    let tag = xml.trim().strip_prefix('<')?;
    let mut quote = None;
    let mut close = None;
    for (index, ch) in tag.char_indices() {
        match quote {
            Some(open) if ch == open => quote = None,
            Some(_) => {}
            None if ch == '"' || ch == '\'' => quote = Some(ch),
            None if ch == '>' => {
                close = Some(index);
                break;
            }
            None => {}
        }
    }
    let close = close?;
    let head = tag[..close].strip_suffix('/')?;
    if close + 1 != tag.len() {
        return None;
    }
    let name = head
        .split(|ch: char| ch.is_whitespace() || ch == '/')
        .next()
        .filter(|name| !name.is_empty())?;
    Some(if name.ends_with("End") {
        yrs::Assoc::Before
    } else {
        yrs::Assoc::After
    })
}

fn paragraph_units(
    paragraph: &Value,
    styles: &StyleResolver,
    extra_run_formatting: Option<&Value>,
    source: &BTreeMap<String, String>,
) -> ParagraphUnits {
    let mut units = Vec::new();
    let mut omitted = Vec::new();
    let mut breaks = Vec::new();
    let mut opaque_sequences = Vec::new();
    let mut comment_marks = Vec::new();
    let mut raw_marks = Vec::new();
    let mut move_range_starts = HashMap::new();
    let mut boundaries = Some(Vec::new());
    let mut unit_counts = Vec::new();
    let style_formatting = paragraph_style_formatting(paragraph, styles, extra_run_formatting);
    for content in array(field(Some(paragraph), "content")) {
        let start = units.len();
        let mut seeded_raw = false;
        match string(field(Some(content), "type")).unwrap_or_default() {
            "commentRangeStart" | "commentRangeEnd" => {
                if let Some(id) = field(Some(content), "id") {
                    comment_marks.push(CommentMark {
                        unit: start,
                        start: string(field(Some(content), "type")) == Some("commentRangeStart"),
                        id: js_string(id),
                    });
                }
            }
            kind @ ("moveFromRangeStart" | "moveToRangeStart" | "moveFromRangeEnd"
            | "moveToRangeEnd") => {
                let element = match kind {
                    "moveFromRangeStart" => "w:moveFromRangeStart",
                    "moveToRangeStart" => "w:moveToRangeStart",
                    "moveFromRangeEnd" => "w:moveFromRangeEnd",
                    _ => "w:moveToRangeEnd",
                };
                if let Some(id) = field(Some(content), "id").and_then(Value::as_f64) {
                    let range = (kind.starts_with("moveFrom"), js_number(id));
                    let mut writer = XmlWriter::with_capacity(80);
                    writer.start_element(element).attribute("w:id", &range.1);
                    let assoc = if kind.ends_with("Start") {
                        move_range_starts.insert(range, start);
                        for (key, attribute) in [
                            ("author", "w:author"),
                            ("date", "w:date"),
                            ("name", "w:name"),
                        ] {
                            if let Some(value) = string(field(Some(content), key)) {
                                writer.attribute(attribute, value);
                            }
                        }
                        Assoc::After
                    } else if move_range_starts.get(&range) == Some(&start) {
                        Assoc::After
                    } else {
                        Assoc::Before
                    };
                    writer.end_element();
                    raw_marks.push(RawMark {
                        unit: start,
                        assoc,
                        xml: writer.finish(),
                    });
                }
            }
            "run" => {
                let run_units =
                    run_to_units(content, style_formatting.as_deref(), styles, &[], source);
                if let Some(run_boundaries) = &mut boundaries {
                    if let Some(boundary) = run_boundary(content, &run_units, source) {
                        run_boundaries.push(boundary);
                    } else {
                        boundaries = None;
                    }
                }
                units.extend(run_units);
            }
            "hyperlink" => {
                boundaries = None;
                opaque_sequences.extend(hyperlink_sequence_names(content));
                let linked = hyperlink_to_units(
                    content,
                    style_formatting.as_deref(),
                    styles,
                    &[],
                    source,
                    &mut opaque_sequences,
                );
                units.extend(linked);
            }
            "simpleField" | "complexField" => {
                boundaries = None;
                units.extend(field_to_units(
                    content,
                    style_formatting.as_deref(),
                    styles,
                    source,
                    unit_counts.len(),
                    &mut opaque_sequences,
                ));
            }
            "inlineSdt" => {
                boundaries = None;
                units.push(embed_unit(
                    "sdt",
                    sdt_payload(
                        content,
                        style_formatting.as_deref(),
                        styles,
                        source,
                        &mut opaque_sequences,
                    ),
                    &[],
                    2,
                ));
            }
            "insertion" | "deletion" | "moveFrom" | "moveTo" => {
                boundaries = None;
                units.extend(tracked_to_units(
                    content,
                    style_formatting.as_deref(),
                    styles,
                    source,
                    &mut opaque_sequences,
                ));
            }
            "mathEquation" => {
                boundaries = None;
                units.push(embed_unit("math", math_payload(content), &[], 1));
            }
            "rawXml"
                if !kept_word_inline(string(field(Some(content), "xml")).unwrap_or_default()) => {}
            "rawXml" => {
                let xml = string(field(Some(content), "xml")).unwrap_or_default();
                if let Some(assoc) = raw_mark_assoc(xml) {
                    raw_marks.push(RawMark {
                        unit: start,
                        assoc,
                        xml: xml.to_owned(),
                    });
                } else {
                    seeded_raw = true;
                    let payload = JsonObject::from([("xml".to_owned(), json!(xml))]);
                    units.push(embed_unit(RAW_INLINE_KIND, payload, &[], 1));
                    if let Some(run_boundaries) = &mut boundaries {
                        run_boundaries.push(json!({ "text": "\u{fffc}", "formatsRun": false }));
                    }
                }
            }
            "bookmarkStart" | "bookmarkEnd" => {}
            _ => boundaries = None,
        }
        content_breaks(content, start, styles, source, &mut breaks, true, false);
        let mut elements = Vec::new();
        if !seeded_raw {
            unmodelled_nodes(content, &mut elements);
        }
        if !elements.is_empty() {
            let kind = string(field(Some(content), "type")).unwrap_or_default();
            let (unit, in_control) = match kind {
                "inlineSdt" => (units.len() - 1, true),
                "run" => (start + run_prefix_units(content), false),
                "rawXml" => (start, false),
                _ => (units.len(), false),
            };
            omitted.extend(elements.into_iter().map(|element| Omitted {
                unit,
                element,
                in_control,
            }));
        }
        unit_counts.push(units.len() - start);
    }
    let attrs = paragraph_attrs(paragraph, styles, &units, &unit_counts, boundaries);
    ParagraphUnits {
        ppr: para_attrs_to_ppr(attrs),
        units,
        unit_counts,
        comment_marks,
        raw_marks,
        omitted,
        breaks,
        opaque_sequences,
    }
}

/// Units a run seeds before its first unmodelled drawing.
fn run_prefix_units(run: &Value) -> usize {
    array(field(Some(run), "content"))
        .iter()
        .map(run_content_unit_count)
        .sum()
}

fn floating_run_content(content: &Value) -> bool {
    match string(field(Some(content), "type")) {
        Some("drawing") => {
            let wrap = field(field(Some(content), "image"), "wrap");
            string(field(wrap, "type")).is_some_and(|kind| !crate::bridge::inline_wrap(Some(kind)))
        }
        Some("shape") => {
            let shape = field(Some(content), "shape");
            field(shape, "wrap").is_some_and(|wrap| {
                !wrap.is_null() && !crate::bridge::inline_wrap(string(field(Some(wrap), "type")))
            }) || field(shape, "position").is_some_and(|position| !position.is_null())
        }
        _ => false,
    }
}

fn run_tokens(run: &Value, tokens: &mut Vec<&'static str>) {
    for content in array(field(Some(run), "content")) {
        if string(field(Some(content), "type")) == Some("break")
            && matches!(
                string(field(Some(content), "breakType")),
                Some("page" | "column")
            )
        {
            tokens.push(
                if string(field(Some(content), "breakType")) == Some("column") {
                    "columnBreak"
                } else {
                    "pageBreak"
                },
            );
        } else if floating_run_content(content) {
            tokens.push("floating");
        } else if string(field(Some(content), "type")) != Some("text")
            || !string(field(Some(content), "text"))
                .unwrap_or_default()
                .is_empty()
        {
            tokens.push("visible");
        }
    }
}

fn is_field(content: &Value) -> bool {
    matches!(
        string(field(Some(content), "type")),
        Some("simpleField" | "complexField")
    )
}

/// What of `content` flows in a line, in order. A field inside a change is one visible unit where
/// those are read, and the breaks in its text stay inside it.
fn inline_tokens(content: &[Value], tokens: &mut Vec<&'static str>) {
    for item in content {
        match string(field(Some(item), "type")).unwrap_or_default() {
            "run" => run_tokens(item, tokens),
            "hyperlink" => {
                for child in array(field(Some(item), "children")) {
                    if string(field(Some(child), "type")) == Some("run") {
                        run_tokens(child, tokens);
                    }
                }
            }
            "simpleField" => {
                for child in array(field(Some(item), "content")) {
                    if string(field(Some(child), "type")) == Some("run") {
                        run_tokens(child, tokens);
                    }
                }
            }
            "complexField" => {
                for key in ["fieldCode", "fieldResult"] {
                    for child in array(field(Some(item), key)) {
                        run_tokens(child, tokens);
                    }
                }
            }
            "inlineSdt" => inline_tokens(array(field(Some(item), "content")), tokens),
            "insertion" | "deletion" | "moveFrom" | "moveTo" => {
                for child in array(field(Some(item), "content")) {
                    if docx_parse::xml::reads_fields_in_changes() && is_field(child) {
                        tokens.push("visible");
                    } else if string(field(Some(child), "type")) == Some("run") {
                        run_tokens(child, tokens);
                    }
                }
            }
            "mathEquation" => tokens.push("visible"),
            _ => {}
        }
    }
}

/// A paragraph's flow tokens. Floating content before the first break takes
/// no line room, so it drops out; after a break it is content on the next page.
fn paragraph_tokens(paragraph: &Value) -> Vec<&'static str> {
    let mut tokens = Vec::new();
    inline_tokens(array(field(Some(paragraph), "content")), &mut tokens);
    let first_break = tokens
        .iter()
        .position(|token| matches!(*token, "pageBreak" | "columnBreak"));
    tokens
        .into_iter()
        .enumerate()
        .filter_map(|(index, token)| match token {
            "floating" => first_break
                .is_some_and(|first| index > first)
                .then_some("visible"),
            _ => Some(token),
        })
        .collect()
}

fn paragraph_starts_with_page_break(paragraph: &Value) -> bool {
    let tokens = paragraph_tokens(paragraph);
    tokens.first() == Some(&"pageBreak") && tokens.contains(&"visible")
}

fn paragraph_flow_breaks(paragraph: &Value) -> (Vec<&'static str>, Vec<&'static str>) {
    let tokens = paragraph_tokens(paragraph);
    if !tokens.contains(&"visible") {
        let split = tokens
            .iter()
            .rposition(|token| *token == "columnBreak")
            .map_or(0, |index| index + 1);
        return (tokens[..split].to_vec(), tokens[split..].to_vec());
    }
    let mut leading = None;
    let mut trailing = Vec::new();
    let mut visible = false;
    for token in tokens {
        if matches!(token, "pageBreak" | "columnBreak") {
            if visible || leading.is_some() {
                trailing.push(token);
            } else {
                leading = Some(token);
            }
        } else {
            visible = true;
        }
    }
    (
        leading
            .filter(|kind| *kind == "columnBreak")
            .into_iter()
            .collect(),
        trailing,
    )
}

fn modifier(value: &str) -> f64 {
    let prefix: String = value
        .chars()
        .take_while(|character| character.is_ascii_hexdigit())
        .collect();
    u8::from_str_radix(&prefix, 16)
        .map(|value| f64::from(value) / 255.0)
        .unwrap_or(1.0)
}

fn rgb_channels(value: &str) -> [u8; 3] {
    let mut normalized = value.trim_start_matches('#').to_owned();
    while normalized.len() < 6 {
        normalized.insert(0, '0');
    }
    normalized.truncate(6);
    [
        u8::from_str_radix(&normalized[0..2], 16).unwrap_or(0),
        u8::from_str_radix(&normalized[2..4], 16).unwrap_or(0),
        u8::from_str_radix(&normalized[4..6], 16).unwrap_or(0),
    ]
}

fn resolve_color_to_hex(color: Option<&Value>, theme: Option<&Value>) -> Option<String> {
    let color = object(color)?;
    if truthy(color.get("auto")) {
        return None;
    }
    if let Some(theme_color) = string(color.get("themeColor"))
        && let Some(theme) = theme
    {
        let slot = match theme_color {
            "dark1" | "text1" | "tx1" => "dk1",
            "light1" | "background1" | "bg1" => "lt1",
            "dark2" | "text2" | "tx2" => "dk2",
            "light2" | "background2" | "bg2" => "lt2",
            "hyperlink" => "hlink",
            "followedHyperlink" => "folHlink",
            value => value,
        };
        let known = [
            "dk1", "lt1", "dk2", "lt2", "accent1", "accent2", "accent3", "accent4", "accent5",
            "accent6", "hlink", "folHlink",
        ];
        let mut hex = if known.contains(&slot) {
            string(field(field(Some(theme), "colorScheme"), slot))
                .or_else(|| string(color.get("rgb")))
                .unwrap_or("000000")
                .to_owned()
        } else {
            string(color.get("rgb")).unwrap_or("000000").to_owned()
        };
        let mut channels = rgb_channels(&hex);
        if let Some(tint) = string(color.get("themeTint")) {
            let tint = modifier(tint);
            channels = channels
                .map(|channel| (f64::from(channel) * tint + 255.0 * (1.0 - tint)).round() as u8);
        } else if let Some(shade) = string(color.get("themeShade")) {
            let shade = modifier(shade);
            channels = channels.map(|channel| (f64::from(channel) * shade).round() as u8);
        }
        hex = format!("{:02X}{:02X}{:02X}", channels[0], channels[1], channels[2]);
        return Some(hex);
    }
    string(color.get("rgb"))
        .filter(|value| *value != "auto")
        .map(|value| value.trim_start_matches('#').to_ascii_uppercase())
}

fn row_grid_before(row: &Value) -> usize {
    number(field(field(Some(row), "formatting"), "gridBefore"))
        .filter(|value| value.is_finite())
        .unwrap_or(0.0)
        .clamp(0.0, f64::from(u16::MAX)) as usize
}

fn cell_grid_span(cell: &Value) -> usize {
    number(field(field(Some(cell), "formatting"), "gridSpan")).unwrap_or(1.0) as usize
}

/// Whether a source cell holds nothing but empty paragraphs, and no tracked change.
fn is_blank_cell(cell: &Value) -> bool {
    field(Some(cell), "structuralChange").is_none()
        && array(field(Some(cell), "propertyChanges")).is_empty()
        && array(field(Some(cell), "content")).iter().all(|block| {
            string(field(Some(block), "type")) == Some("paragraph")
                && array(field(Some(block), "content")).is_empty()
                && array(field(Some(block), "propertyChanges")).is_empty()
                && field(Some(block), "pPrIns").is_none()
                && field(Some(block), "pPrDel").is_none()
        })
}

/// Whether two source cells have the same borders and shading.
fn same_look(a: &Value, b: &Value) -> bool {
    ["borders", "shading"].iter().all(|key| {
        let look = |cell| field(field(Some(cell), "formatting"), key);
        look(a) == look(b)
    })
}

/// The tracked insertion and deletion of a source row.
fn row_changes(row: &Value) -> [Option<&Value>; 2] {
    ["structuralChange", "structuralDeletion"].map(|key| field(Some(row), key))
}

fn calculate_row_spans(table: &Value) -> BTreeMap<(usize, usize), (usize, bool)> {
    let mut result = BTreeMap::new();
    let mut active = BTreeMap::<usize, (usize, usize)>::new();
    let columns = table_column_count(table);
    let rows = array(field(Some(table), "rows"));
    let mut joined = false;
    for (row_index, row) in rows.iter().enumerate() {
        let mut column = row_grid_before(row);
        let cells: Vec<_> = array(field(Some(row), "cells"))
            .iter()
            .map(|cell| {
                let current = column;
                let span = cell_grid_span(cell);
                column = column.saturating_add(span);
                (
                    current,
                    span,
                    string(field(field(Some(cell), "formatting"), "vMerge")),
                )
            })
            .collect();
        let continues = cells
            .iter()
            .all(|(column, _, merge)| *merge == Some("continue") && active.contains_key(column));
        // Joining leaves the row no cell, so the merges must fill it and hide nothing in it.
        // They start and end together and share one row change, so no row goes without the rest.
        let owner = active.get(&0).map(|(start, _)| *start);
        let joins = continues
            && row_grid_before(row) == 0
            && column == columns
            && cells.iter().all(|(column, span, _)| {
                active
                    .get(column)
                    .is_some_and(|(start, width)| Some(*start) == owner && width == span)
            })
            && owner.is_some_and(|start| {
                let owners = array(field(Some(&rows[start]), "cells"));
                row_changes(&rows[start]) == row_changes(row)
                    && (array(field(Some(row), "cells")).iter().zip(owners))
                        .all(|(cell, owner)| is_blank_cell(cell) && same_look(cell, owner))
            });
        if joined && !joins {
            active.clear();
        }
        joined = joins;
        if continues && !joins {
            for (column, ..) in cells {
                active.remove(&column);
                result.insert((row_index, column), (1, false));
            }
            continue;
        }
        for (column, span, merge) in cells {
            match merge {
                Some("restart") => {
                    active.insert(column, (row_index, span));
                    result.insert((row_index, column), (1, false));
                }
                Some("continue") => {
                    if let Some((start, _)) = active.get(&column).copied() {
                        if let Some(owner) = result.get_mut(&(start, column)) {
                            owner.0 += 1;
                        }
                        result.insert((row_index, column), (1, true));
                    } else {
                        result.insert((row_index, column), (1, false));
                    }
                }
                _ => {
                    active.remove(&column);
                    result.insert((row_index, column), (1, false));
                }
            }
        }
    }
    result
}

fn revision_attrs(info: &Value) -> Value {
    json!({
        "revisionId": nullish(field(Some(info), "id")),
        "author": nullish(field(Some(info), "author")),
        "date": nullish(field(Some(info), "date"))
    })
}

/// Maps each physical cell edge to the border side that feeds it: the matching
/// outer side where the cell sits on the boundary, `insideH`/`insideV` within.
pub(crate) fn border_side_sources(
    first_row: bool,
    last_row: bool,
    first_column: bool,
    last_column: bool,
) -> [(&'static str, &'static str); 4] {
    [
        ("top", if first_row { "top" } else { "insideH" }),
        ("bottom", if last_row { "bottom" } else { "insideH" }),
        ("left", if first_column { "left" } else { "insideV" }),
        ("right", if last_column { "right" } else { "insideV" }),
    ]
}

/// The bottom line a cell merged over `rowspan` rows from `row_index` has in its last row: that of
/// the cell there, else the table's or its style's for that row. `None` where seeding gave the
/// merged cell the same line, and where only its first cell draws a line of its own.
fn last_row_line(
    table: &Value,
    style_context: &TableStyleContext<'_>,
    first: &Value,
    attrs: &JsonObject,
    (row_index, rowspan): (usize, usize),
    (start_column, end_column, grid_before): (usize, usize, usize),
) -> Option<MergedLine> {
    let rows = array(field(Some(table), "rows"));
    let last_index = row_index + rowspan - 1;
    let last_row = rows.get(last_index)?;
    let last = cell_at_column(last_row, start_column + grid_before)?;
    let own = |cell| {
        let borders = field(field(Some(cell), "formatting"), "borders");
        field(borders, "bottom").filter(|line| !line.is_null())
    };
    let drawn = |line: &Value| {
        !line.is_null() && !matches!(string(field(Some(line), "style")), Some("none" | "nil"))
    };
    let inherited = own(last).is_none();
    if own(first).is_some_and(drawn) && inherited {
        return None;
    }
    let start = (start_column + grid_before).checked_sub(row_grid_before(last_row))?;
    let end = start + (end_column - start_column);
    let outer = cell_outer_edges(rows.len(), last_index, start, end, row_total_columns(table));
    let style_cell = table_cell_style_properties(
        table,
        style_context.style,
        last_index,
        start,
        end,
        style_context.column_count,
        1,
        outer,
    );
    let borders = cell_borders(
        field(Some(last), "formatting"),
        style_context.borders,
        field(style_cell.as_ref(), "borders"),
        truthy(field(field(Some(table), "formatting"), "bidi")),
        outer[0],
        outer[1],
        outer[2],
        outer[3],
    );
    let last = nullish(field(borders.as_ref(), "bottom"));
    let seeded = nullish(field(attrs.get("borders"), "bottom"));
    let plain = |value| any_from_value(drop_nulls(value)).unwrap_or(Any::Null);
    let differs = last != seeded && (drawn(&last) || drawn(&seeded));
    (differs || !inherited && !drawn(&last)).then(|| MergedLine {
        last: plain(last),
        borders: plain(nullish(attrs.get("borders"))),
        shape: 0,
    })
}

/// The cell of `row` that starts at grid column `start`.
fn cell_at_column(row: &Value, start: usize) -> Option<&Value> {
    let mut column = row_grid_before(row);
    array(field(Some(row), "cells")).iter().find(|cell| {
        let at = column;
        column = column.saturating_add(cell_grid_span(cell));
        at == start
    })
}

/// Whether the borders `a` have every side of the borders `b`, diagonals aside.
fn has_sides_of(a: &Any, b: &Any) -> bool {
    let Any::Map(sides) = b else {
        return true;
    };
    sides
        .iter()
        .filter(|(key, _)| !matches!(key.as_str(), "tl2br" | "tr2bl"))
        .all(|(key, side)| match a {
            Any::Map(a) => a.get(key).is_some_and(|a| same_any(a, side)),
            _ => false,
        })
}

pub(crate) fn same_any(a: &Any, b: &Any) -> bool {
    let number = |value: &Any| match value {
        Any::Number(value) => Some(*value),
        Any::BigInt(value) => Some(*value as f64),
        _ => None,
    };
    match (a, b) {
        (Any::Map(a), Any::Map(b)) => {
            a.len() == b.len()
                && a.iter()
                    .all(|(key, a)| b.get(key).is_some_and(|b| same_any(a, b)))
        }
        _ => a == b || number(a).is_some_and(|a| number(b) == Some(a)),
    }
}

/// The sides with `start` and `end` read as `left` and `right` where the file names only those.
/// A `bidi` table keeps them as they are.
fn left_right_borders(borders: Option<&Value>, bidi: bool) -> Option<Cow<'_, Value>> {
    let borders = borders?;
    let given = |side: &str| field(Some(borders), side).is_some_and(|line| !line.is_null());
    let names: Vec<_> = [("start", "left"), ("end", "right")]
        .into_iter()
        .filter(|(name, side)| !bidi && given(name) && !given(side))
        .collect();
    if names.is_empty() {
        return Some(Cow::Borrowed(borders));
    }
    let mut sides = object(Some(borders))?.clone();
    for (name, side) in names {
        if let Some(line) = sides.remove(name) {
            sides.insert(side.to_owned(), line);
        }
    }
    Some(Cow::Owned(Value::Object(sides)))
}

fn cell_borders(
    formatting: Option<&Value>,
    table_borders: Option<&Value>,
    style_borders: Option<&Value>,
    bidi: bool,
    first_row: bool,
    last_row: bool,
    first_column: bool,
    last_column: bool,
) -> Option<Value> {
    let table_borders = left_right_borders(table_borders, bidi);
    let own = left_right_borders(field(formatting, "borders"), bidi);
    let inherited = object(table_borders.as_deref()).map(|borders| {
        Value::Object(
            border_side_sources(first_row, last_row, first_column, last_column)
                .into_iter()
                .map(|(edge, source)| (edge.to_owned(), nullish(borders.get(source))))
                .collect(),
        )
    });
    let inherited = merge_plain(inherited.as_ref(), style_borders);
    merge_plain(inherited.as_ref(), own.as_deref())
}

pub(crate) fn synthesized_cell_width(
    widths: &[Option<f64>],
    total_width: f64,
    start_column: usize,
    colspan: usize,
) -> Option<f64> {
    (!widths.is_empty() && total_width > 0.0).then(|| {
        let cell_width: f64 = widths
            .iter()
            .skip(start_column)
            .take(colspan)
            .flatten()
            .sum();
        (cell_width / total_width * 100.0).round()
    })
}

struct CellOptions<'a> {
    is_header: bool,
    rowspan: usize,
    grid_width: Option<f64>,
    first_row: bool,
    last_row: bool,
    first_column: bool,
    last_column: bool,
    table_borders: Option<&'a Value>,
    style_cell: Option<&'a Value>,
    default_margins: Option<&'a Value>,
    row_margins: bool,
    theme: Option<&'a Value>,
    table_bidi: bool,
}

fn structural_attrs(mut attrs: JsonObject, skipped: &[&str]) -> JsonObject {
    attrs.retain(|key, value| !skipped.contains(&key.as_str()) && !value.is_null());
    attrs.values_mut().for_each(drop_nulls_in_place);
    attrs
}

/// The formatting of a cell as every version stores it: without a `w:noWrap` that is off, which
/// saves read from the source.
fn stored_cell_formatting(formatting: Option<&Value>) -> Value {
    let mut stored = nullish(formatting);
    if let Some(properties) = stored.as_object_mut()
        && properties.get("noWrap") == Some(&Value::Bool(false))
    {
        properties.remove("noWrap");
        if properties.is_empty() {
            return Value::Null;
        }
    }
    stored
}

/// The tracked formatting changes of a cell as every version stores them.
fn stored_cell_changes(changes: &[Value]) -> Vec<Value> {
    changes
        .iter()
        .filter_map(|change| {
            let mut stored = change.clone();
            let entry = stored.as_object_mut()?;
            for key in ["previousFormatting", "currentFormatting"] {
                match stored_cell_formatting(entry.get(key)) {
                    Value::Null => entry.remove(key),
                    formatting => entry.insert(key.to_owned(), formatting),
                };
            }
            (entry.contains_key("previousFormatting") || entry.contains_key("currentFormatting"))
                .then_some(stored)
        })
        .collect()
}

fn project_cell<'a>(cell: &'a Value, options: CellOptions<'_>) -> ProjectedCell<'a> {
    let formatting = field(Some(cell), "formatting");
    let shading = field(formatting, "shading")
        .filter(|value| !value.is_null())
        .or_else(|| field(options.style_cell, "shading"));
    let background = if string(field(shading, "pattern")) == Some("solid") {
        Some(
            resolve_color_to_hex(field(shading, "color"), options.theme)
                .unwrap_or_else(|| "000000".to_string()),
        )
    } else {
        resolve_color_to_hex(field(shading, "fill"), options.theme)
    };
    let width = field(field(formatting, "width"), "value")
        .cloned()
        .or_else(|| options.grid_width.map(|value| json!(value)));
    let width_type = field(field(formatting, "width"), "type")
        .cloned()
        .or_else(|| options.grid_width.map(|_| Value::String("pct".to_owned())));
    let margins = if let Some(margins) = field(formatting, "margins") {
        Some(json!({
            "top": nullish(field(field(Some(margins), "top"), "value")),
            "bottom": nullish(field(field(Some(margins), "bottom"), "value")),
            "left": nullish(
                field(field(Some(margins), "left"), "value").or_else(|| {
                    field(
                        field(Some(margins), if options.table_bidi { "end" } else { "start" }),
                        "value",
                    )
                })
            ),
            "right": nullish(
                field(field(Some(margins), "right"), "value").or_else(|| {
                    field(
                        field(Some(margins), if options.table_bidi { "start" } else { "end" }),
                        "value",
                    )
                })
            )
        }))
    } else if options.row_margins {
        None
    } else {
        options.default_margins.cloned()
    };
    let mut attrs = map_from_value(json!({
        "colspan": number(field(formatting, "gridSpan")).unwrap_or(1.0),
        "rowspan": options.rowspan,
        "width": width,
        "widthType": width_type,
        "verticalAlign": nullish(field(formatting, "verticalAlign")),
        "backgroundColor": background,
        "borders": cell_borders(
            formatting,
            options.table_borders,
            field(options.style_cell, "borders"),
            options.table_bidi,
            options.first_row,
            options.last_row,
            options.first_column,
            options.last_column,
        ),
        "margins": margins,
        "textDirection": nullish(field(formatting, "textDirection")),
        "noWrap": boolean(field(formatting, "noWrap")).unwrap_or(false),
        "_originalFormatting": stored_cell_formatting(formatting),
        "_originalResolvedFill": background
    }));
    if let Some(change) = field(Some(cell), "structuralChange") {
        let info = revision_attrs(field(Some(change), "info").unwrap_or(&Value::Null));
        match string(field(Some(change), "type")).unwrap_or_default() {
            "tableCellInsertion" => {
                attrs.insert(
                    "cellMarker".to_owned(),
                    json!({ "kind": "ins", "info": info }),
                );
            }
            "tableCellDeletion" => {
                attrs.insert(
                    "cellMarker".to_owned(),
                    json!({ "kind": "del", "info": info }),
                );
            }
            "tableCellMerge" => {
                let mut marker = json!({
                    "kind": "merge",
                    "info": info,
                    "vMerge": string(field(Some(change), "vMerge")).unwrap_or("cont")
                });
                if let Some(value) =
                    string(field(Some(change), "vMergeOrig")).filter(|value| !value.is_empty())
                {
                    marker
                        .as_object_mut()
                        .unwrap()
                        .insert("vMergeOrig".to_owned(), Value::String(value.to_owned()));
                }
                attrs.insert("cellMarker".to_owned(), marker);
            }
            _ => {}
        }
    }
    let changes = stored_cell_changes(array(field(Some(cell), "propertyChanges")));
    if !changes.is_empty() {
        attrs.insert("tcPrChange".to_owned(), Value::Array(changes));
    }
    let mut attrs = structural_attrs(attrs, &[]);
    if options.is_header {
        attrs.insert("header".to_owned(), Value::Bool(true));
    }
    let content = array(field(Some(cell), "content"));
    ProjectedCell {
        last_line: None,
        paragraph_formatting: None,
        run_formatting: None,
        attrs,
        content: if content.is_empty() {
            Cow::Owned(vec![json!({ "type": "paragraph", "content": [] })])
        } else {
            Cow::Borrowed(content)
        },
    }
}

struct TableStyleContext<'a> {
    column_count: usize,
    style: Option<&'a Value>,
    borders: Option<&'a Value>,
    margins: Option<&'a Value>,
    row_margins: bool,
    theme: Option<&'a Value>,
}

fn table_column_count(table: &Value) -> usize {
    array(field(Some(table), "rows"))
        .iter()
        .map(|row| {
            let row_formatting = field(Some(row), "formatting");
            let before = number(field(row_formatting, "gridBefore")).unwrap_or(0.0) as usize;
            let after = number(field(row_formatting, "gridAfter")).unwrap_or(0.0) as usize;
            array(field(Some(row), "cells"))
                .iter()
                .map(cell_grid_span)
                .fold(before.saturating_add(after), usize::saturating_add)
        })
        .max()
        .unwrap_or(0)
        .max(array(field(Some(table), "columnWidths")).len())
}

fn table_cell_style_formatting(
    table: &Value,
    style: Option<&Value>,
    row_index: usize,
    start_column: usize,
    end_column: usize,
    columns: usize,
    property: &str,
) -> Option<Value> {
    let merge = |target: Option<&Value>, source: Option<&Value>| {
        if property == "rPr" {
            merge_text_formatting(target, source)
        } else {
            merge_paragraph_formatting(target, source)
        }
    };
    let mut result = field(style, property).cloned();
    let parts = array(field(style, "tblStylePr"));
    if !parts
        .iter()
        .any(|part| field(Some(part), property).is_some())
    {
        return result;
    }
    for (region, _) in table_style_regions(
        table,
        style,
        row_index,
        start_column,
        end_column,
        columns,
        1,
    ) {
        if region == "wholeTable" && property != "rPr" {
            continue;
        }
        let conditional = parts
            .iter()
            .find(|part| string(field(Some(part), "type")) == Some(region));
        result = merge(result.as_ref(), field(conditional, property));
    }
    result
}

/// Whether a cell takes its top, bottom, left and right border from the table's outer sides.
fn cell_outer_edges(
    rows: usize,
    row_index: usize,
    start_column: usize,
    end_column: usize,
    total_columns: usize,
) -> [bool; 4] {
    [
        row_index == 0,
        row_index + 1 == rows,
        start_column == 0,
        end_column == total_columns,
    ]
}

/// The shading and edge borders a cell takes from its table style's `tcPr` and active
/// conditional parts.
fn table_cell_style_properties(
    table: &Value,
    style: Option<&Value>,
    row_index: usize,
    start_column: usize,
    end_column: usize,
    columns: usize,
    rowspan: usize,
    outer: [bool; 4],
) -> Option<Value> {
    let parts = array(field(style, "tblStylePr"));
    if field(style, "tcPr").is_none()
        && !parts.iter().any(|part| field(Some(part), "tcPr").is_some())
    {
        return None;
    }
    let regions = table_style_regions(
        table,
        style,
        row_index,
        start_column,
        end_column,
        columns,
        rowspan,
    );
    let ltr = !truthy(field(field(Some(table), "formatting"), "bidi"));
    let outer = [outer[0], outer[1], outer[2] && ltr, outer[3] && ltr];
    let mut shading = field(field(style, "tcPr"), "shading");
    let layers = regions
        .into_iter()
        .filter(|(region, _)| *region != "wholeTable")
        .map(|(region, edges)| {
            let conditional = parts
                .iter()
                .find(|part| string(field(Some(part), "type")) == Some(region));
            (
                field(conditional, "tcPr"),
                edges,
                region.starts_with("band"),
            )
        });
    let mut borders = Map::new();
    for (properties, [top, bottom, left, right], band) in layers {
        if let Some(value) = field(properties, "shading") {
            shading = Some(value);
        }
        let sides = left_right_borders(field(properties, "borders"), !ltr);
        if let Some(sides) = object(sides.as_deref()) {
            for ((edge, side), on_outer) in border_side_sources(top, bottom, left, right)
                .into_iter()
                .zip(outer)
            {
                let Some(border) = sides.get(side) else {
                    continue;
                };
                let cleared = matches!(string(field(Some(border), "style")), Some("nil" | "none"));
                if band && on_outer && cleared {
                    borders.remove(edge);
                } else {
                    borders.insert(edge.to_owned(), border.clone());
                }
            }
        }
    }
    (shading.is_some() || !borders.is_empty()).then(|| {
        json!({
            "shading": nullish(shading),
            "borders": (!borders.is_empty()).then_some(Value::Object(borders))
        })
    })
}

/// Which parts of its style a table applies: its own look, else that of the style.
fn table_look<'a>(
    formatting: Option<&'a Value>,
    style: Option<&'a Value>,
) -> impl Fn(&str, u32) -> bool + 'a {
    let look = field(formatting, "look").or_else(|| field(field(style, "tblPr"), "look"));
    let mask = string(field(look, "value"))
        .and_then(|value| u32::from_str_radix(value, 16).ok())
        .unwrap_or(if look.is_none() { 0x04a0 } else { 0 });
    let named = [
        "firstRow",
        "lastRow",
        "firstColumn",
        "lastColumn",
        "noHBand",
        "noVBand",
    ]
    .into_iter()
    .any(|key| boolean(field(look, key)).is_some());
    move |key, bit| {
        if named {
            boolean(field(look, key)) == Some(true)
        } else {
            mask & bit != 0
        }
    }
}

/// Whether a table of the parsed model shape formats its first row as a header.
pub(crate) fn table_has_header_row(table: &Value, source: Option<&SourceMetadata>) -> bool {
    let formatting = field(Some(table), "formatting");
    let style = source.and_then(|source| table_style_borders(formatting, &source.styles).0);
    table_look(formatting, style)("firstRow", 0x20)
}

/// The table style regions active for a cell in precedence order, each with whether the cell
/// sits on the region's top, bottom, left and right edge.
fn table_style_regions(
    table: &Value,
    style: Option<&Value>,
    row_index: usize,
    start_column: usize,
    end_column: usize,
    columns: usize,
    rowspan: usize,
) -> Vec<(&'static str, [bool; 4])> {
    let formatting = field(Some(table), "formatting");
    let style_formatting = field(style, "tblPr");
    let flag = table_look(formatting, style);
    let first_row = flag("firstRow", 0x20);
    let last_row = flag("lastRow", 0x40);
    let first_column = flag("firstColumn", 0x80);
    let last_column = flag("lastColumn", 0x100);
    let rows = array(field(Some(table), "rows"));
    let grid_before = number(field(
        field(rows.get(row_index), "formatting"),
        "gridBefore",
    ))
    .unwrap_or(0.0) as usize;
    let start_column = start_column + grid_before;
    let end_column = end_column + grid_before;
    let at_first_row = first_row && row_index == 0;
    let at_last_row = last_row && row_index + 1 == rows.len();
    let at_first_column = first_column && start_column == 0;
    let at_last_column = last_column && end_column == columns;
    let band_size = |key| {
        number(field(formatting, key).or_else(|| field(style_formatting, key))).unwrap_or(0.0)
    };
    let row_band_size = band_size("styleRowBandSize");
    let column_band_size = band_size("styleColBandSize");
    let top = row_index == 0;
    let last_spanned_row = row_index + rowspan.max(1) - 1;
    let bottom = last_spanned_row + 1 >= rows.len();
    let left = start_column == 0;
    let right = end_column == columns;
    let band_of = |position: usize, size: f64| (position as f64 / size).floor();
    let mut regions = vec![("wholeTable", [top, bottom, left, right])];
    if !flag("noHBand", 0x200) && !at_first_row && !at_last_row && row_band_size > 0.0 {
        let position = row_index.saturating_sub(usize::from(first_row));
        let band = band_of(position, row_band_size);
        let body_end = rows.len().saturating_sub(usize::from(last_row));
        regions.push((
            if band % 2.0 == 0.0 {
                "band1Horz"
            } else {
                "band2Horz"
            },
            [
                position == 0 || band_of(position - 1, row_band_size) != band,
                last_spanned_row + 1 >= body_end
                    || band_of(position + last_spanned_row - row_index + 1, row_band_size)
                        != band_of(position + last_spanned_row - row_index, row_band_size),
                left,
                right,
            ],
        ));
    }
    if !flag("noVBand", 0x400) && !at_first_column && !at_last_column && column_band_size > 0.0 {
        let position = start_column.saturating_sub(usize::from(first_column));
        let band = band_of(position, column_band_size);
        let last = end_column.saturating_sub(usize::from(first_column) + 1);
        let body_end = columns.saturating_sub(usize::from(last_column));
        regions.push((
            if band % 2.0 == 0.0 {
                "band1Vert"
            } else {
                "band2Vert"
            },
            [
                top,
                bottom,
                position == 0 || band_of(position - 1, column_band_size) != band,
                end_column >= body_end
                    || band_of(last + 1, column_band_size) != band_of(last, column_band_size),
            ],
        ));
    }
    for (region, active, edges) in [
        ("firstCol", at_first_column, [top, bottom, true, true]),
        ("lastCol", at_last_column, [top, bottom, true, true]),
        ("firstRow", at_first_row, [true, true, left, right]),
        ("lastRow", at_last_row, [true, true, left, right]),
        ("nwCell", at_first_row && at_first_column, [true; 4]),
        ("neCell", at_first_row && at_last_column, [true; 4]),
        ("swCell", at_last_row && at_first_column, [true; 4]),
        ("seCell", at_last_row && at_last_column, [true; 4]),
    ] {
        if active {
            regions.push((region, edges));
        }
    }
    regions
}

/// The grid columns a row's cells measure their outer edges against.
fn row_total_columns(table: &Value) -> usize {
    let widths = array(field(Some(table), "columnWidths")).len();
    if widths > 0 {
        return widths;
    }
    array(field(Some(table), "rows"))
        .iter()
        .map(|row| {
            array(field(Some(row), "cells"))
                .iter()
                .map(|cell| {
                    number(field(field(Some(cell), "formatting"), "gridSpan")).unwrap_or(1.0)
                        as usize
                })
                .sum()
        })
        .max()
        .unwrap_or(0)
}

fn project_row<'a>(
    row: &'a Value,
    table: &Value,
    row_index: usize,
    row_spans: &BTreeMap<(usize, usize), (usize, bool)>,
    style_context: &TableStyleContext<'_>,
) -> ProjectedRow<'a> {
    let formatting = field(Some(row), "formatting");
    let row_margins = style_context.row_margins;
    let mut attrs = map_from_value(json!({
        "height": nullish(field(field(formatting, "height"), "value")),
        "heightRule": nullish(field(formatting, "heightRule")),
        "isHeader": truthy(field(formatting, "header")),
        "_originalFormatting": nullish(formatting)
    }));
    if let Some(change) = field(Some(row), "structuralChange") {
        let value = revision_attrs(field(Some(change), "info").unwrap_or(&Value::Null));
        match string(field(Some(change), "type")).unwrap_or_default() {
            "tableRowInsertion" => {
                attrs.insert("trIns".to_owned(), value);
            }
            "tableRowDeletion" => {
                attrs.insert("trDel".to_owned(), value);
            }
            _ => {}
        }
    }
    if let Some(info) = field(Some(row), "structuralDeletion")
        && !info.is_null()
        && !attrs.contains_key("trDel")
    {
        attrs.insert("trDel".to_owned(), revision_attrs(info));
    }
    if !array(field(Some(row), "propertyChanges")).is_empty() {
        attrs.insert(
            "trPrChange".to_owned(),
            field(Some(row), "propertyChanges").unwrap().clone(),
        );
    }
    if let Some(attributes) = field(Some(row), "extraAttributes") {
        attrs.insert("_extraAttributes".to_owned(), attributes.clone());
    }
    let widths: Vec<Option<f64>> = array(field(Some(table), "columnWidths"))
        .iter()
        .map(Value::as_f64)
        .collect();
    let total_width: f64 = widths.iter().flatten().sum();
    let rows = array(field(Some(table), "rows"));
    let total_columns = row_total_columns(table);
    let grid_before = row_grid_before(row);
    let cells_source = array(field(Some(row), "cells"));
    let mut column = 0usize;
    let mut cells = Vec::new();
    for cell in cells_source {
        let colspan =
            number(field(field(Some(cell), "formatting"), "gridSpan")).unwrap_or(1.0) as usize;
        let start_column = column;
        let span = row_spans.get(&(row_index, start_column.saturating_add(grid_before)));
        let grid_width = synthesized_cell_width(&widths, total_width, start_column, colspan);
        column += colspan;
        if span.is_some_and(|(_, skip)| *skip) {
            continue;
        }
        let outer = cell_outer_edges(rows.len(), row_index, start_column, column, total_columns);
        let style_cell = table_cell_style_properties(
            table,
            style_context.style,
            row_index,
            start_column,
            column,
            style_context.column_count,
            span.map(|(rowspan, _)| *rowspan).unwrap_or(1),
            outer,
        );
        let mut projected = project_cell(
            cell,
            CellOptions {
                is_header: row_index == 0
                    && truthy(field(
                        field(field(Some(table), "formatting"), "look"),
                        "firstRow",
                    )),
                rowspan: span.map(|(rowspan, _)| *rowspan).unwrap_or(1),
                row_margins,
                grid_width,
                first_row: outer[0],
                last_row: outer[1],
                first_column: outer[2],
                last_column: outer[3],
                table_borders: style_context.borders,
                style_cell: style_cell.as_ref(),
                default_margins: style_context.margins,
                theme: style_context.theme,
                table_bidi: truthy(field(field(Some(table), "formatting"), "bidi")),
            },
        );
        if let Some((rowspan, _)) = span.filter(|(rowspan, _)| *rowspan > 1) {
            projected.last_line = last_row_line(
                table,
                style_context,
                cell,
                &projected.attrs,
                (row_index, *rowspan),
                (start_column, column, grid_before),
            );
        }
        projected.paragraph_formatting = table_cell_style_formatting(
            table,
            style_context.style,
            row_index,
            start_column,
            column,
            style_context.column_count,
            "pPr",
        );
        projected.run_formatting = table_cell_style_formatting(
            table,
            style_context.style,
            row_index,
            start_column,
            column,
            style_context.column_count,
            "rPr",
        );
        cells.push(projected);
    }
    if cells_source.is_empty() {
        let synthetic = if total_columns > 1 {
            json!({
                "type": "tableCell",
                "formatting": { "gridSpan": total_columns },
                "content": [{ "type": "paragraph", "content": [] }]
            })
        } else {
            json!({
                "type": "tableCell",
                "content": [{ "type": "paragraph", "content": [] }]
            })
        };
        let outer = cell_outer_edges(rows.len(), row_index, 0, total_columns, total_columns);
        let style_cell = table_cell_style_properties(
            table,
            style_context.style,
            row_index,
            0,
            total_columns,
            style_context.column_count,
            1,
            outer,
        );
        let projected = project_cell(
            &synthetic,
            CellOptions {
                is_header: row_index == 0
                    && truthy(field(
                        field(field(Some(table), "formatting"), "look"),
                        "firstRow",
                    )),
                rowspan: 1,
                grid_width: (total_width > 0.0).then_some(100.0),
                row_margins,
                first_row: outer[0],
                last_row: outer[1],
                first_column: outer[2],
                last_column: outer[3],
                table_borders: style_context.borders,
                style_cell: style_cell.as_ref(),
                default_margins: style_context.margins,
                theme: style_context.theme,
                table_bidi: truthy(field(field(Some(table), "formatting"), "bidi")),
            },
        );
        cells.push(ProjectedCell {
            last_line: None,
            paragraph_formatting: table_cell_style_formatting(
                table,
                style_context.style,
                row_index,
                0,
                total_columns,
                style_context.column_count,
                "pPr",
            ),
            run_formatting: table_cell_style_formatting(
                table,
                style_context.style,
                row_index,
                0,
                total_columns,
                style_context.column_count,
                "rPr",
            ),
            attrs: projected.attrs,
            content: Cow::Owned(projected.content.into_owned()),
        });
    }
    ProjectedRow {
        attrs: structural_attrs(attrs, &[]),
        cells,
    }
}

/// A table's effective style, its own else the default table style, and its borders: its own,
/// else its style's, else the default table style's.
fn table_style_borders<'a>(
    formatting: Option<&'a Value>,
    styles: &'a StyleResolver,
) -> (Option<&'a Value>, Option<&'a Value>) {
    let default_style = styles.default_style("table");
    let table_style = string(field(formatting, "styleId"))
        .or_else(|| default_style.and_then(|style| string(field(Some(style), "styleId"))))
        .and_then(|id| styles.style(id));
    let borders = field(formatting, "borders")
        .or_else(|| field(field(table_style, "tblPr"), "borders"))
        .or_else(|| field(field(default_style, "tblPr"), "borders"));
    (table_style.or(default_style), borders)
}

fn project_table<'a>(
    table: &'a Value,
    styles: &StyleResolver,
    theme: Option<&Value>,
    compatibility_mode: u8,
) -> ProjectedTable<'a> {
    let formatting = field(Some(table), "formatting");
    let default_style = styles.default_style("table");
    let style_id = string(field(formatting, "styleId"));
    let effective_style_id =
        style_id.or_else(|| default_style.and_then(|style| string(field(Some(style), "styleId"))));
    let table_style = effective_style_id.and_then(|id| styles.style(id));
    let (style, borders) = table_style_borders(formatting, styles);
    let margin_layers: Vec<&Value> = [
        field(formatting, "cellMargins"),
        field(field(table_style, "tblPr"), "cellMargins")
            .filter(|margins| !margins.is_null())
            .or_else(|| field(field(default_style, "tblPr"), "cellMargins")),
    ]
    .into_iter()
    .flatten()
    .filter(|margins| !margins.is_null())
    .collect();
    let margin_side = |keys: &[&str]| {
        margin_layers.iter().find_map(|margins| {
            keys.iter().find_map(|key| {
                field(field(Some(*margins), key), "value").filter(|value| !value.is_null())
            })
        })
    };
    let (logical_left, logical_right) = if truthy(field(formatting, "bidi")) {
        ("end", "start")
    } else {
        ("start", "end")
    };
    let default_margins = (!margin_layers.is_empty()).then(|| {
        drop_nulls(json!({
            "top": nullish(margin_side(&["top"])),
            "bottom": nullish(margin_side(&["bottom"])),
            "left": nullish(margin_side(&["left", logical_left])),
            "right": nullish(margin_side(&["right", logical_right]))
        }))
    });
    let mut based_on = Vec::new();
    let mut visited = BTreeSet::new();
    let mut inherited = table_style;
    while let Some(parent_id) = inherited.and_then(|style| string(field(Some(style), "basedOn"))) {
        if based_on.len() >= 32 || !visited.insert(parent_id.to_owned()) {
            break;
        }
        based_on.insert(0, Value::String(parent_id.to_owned()));
        inherited = styles.style(parent_id);
    }
    let mut original_formatting = object(formatting).cloned().unwrap_or_default();
    original_formatting.insert(
        "styleCascade".to_owned(),
        drop_nulls(json!({
            "selectedStyleId": style_id.filter(|value| !value.is_empty()),
            "defaultStyleId": default_style
                .and_then(|style| string(field(Some(style), "styleId")))
                .filter(|value| !value.is_empty()),
            "basedOnStyleIds": (!based_on.is_empty()).then_some(based_on)
        })),
    );
    let mut attrs = map_from_value(json!({
        "styleId": style_id,
        "width": nullish(field(field(formatting, "width"), "value")),
        "widthType": nullish(field(field(formatting, "width"), "type")),
        "justification": nullish(field(formatting, "justification")),
        "columnWidths": nullish(field(Some(table), "columnWidths")),
        "tableLayout": nullish(field(formatting, "layout")),
        "floating": nullish(field(formatting, "floating")),
        "cellMargins": default_margins,
        "look": nullish(field(formatting, "look")),
        "bidi": truthy(field(formatting, "bidi")).then_some(true),
        "compatibilityMode": if compatibility_mode == 12 {
            Value::Null
        } else {
            json!(compatibility_mode as f64)
        },
        "_originalFormatting": Value::Object(original_formatting)
    }));
    if !array(field(Some(table), "propertyChanges")).is_empty() {
        attrs.insert(
            "tblPrChange".to_owned(),
            field(Some(table), "propertyChanges").unwrap().clone(),
        );
    }
    let row_spans = calculate_row_spans(table);
    let column_count = table_column_count(table);
    let row_margins = array(field(Some(table), "rows")).iter().any(|row| {
        field(field(Some(row), "formatting"), "cellMargins")
            .is_some_and(|margins| !margins.is_null())
    });
    let rows = array(field(Some(table), "rows"))
        .iter()
        .enumerate()
        .map(|(row_index, row)| {
            project_row(
                row,
                table,
                row_index,
                &row_spans,
                &TableStyleContext {
                    column_count,
                    style,
                    borders,
                    margins: default_margins.as_ref(),
                    row_margins,
                    theme,
                },
            )
        })
        .collect();
    ProjectedTable { attrs, rows }
}

fn table_cell_story_id(parent: &str, table: usize, row: usize, cell: usize) -> String {
    format!("{parent}:t{table}:r{row}c{cell}")
}

/// Hands each block of a story the identity `visit_story` seeds it with.
#[derive(Clone, Copy, Default)]
struct BlockCursor {
    paragraph: usize,
    table: usize,
    sdt: usize,
}

impl BlockCursor {
    fn take(&mut self, story_id: &str, block: &Value) -> Option<String> {
        match string(field(Some(block), "type")).unwrap_or_default() {
            "rawXml" => None,
            "paragraph" => {
                let id = string(field(Some(block), "paraId"))
                    .filter(|value| {
                        !value.is_empty() && !truthy(field(Some(block), "repeatedParaId"))
                    })
                    .map_or_else(|| format!("{story_id}:p{}", self.paragraph), str::to_owned);
                self.paragraph += 1;
                Some(id)
            }
            "table" => {
                let id = format!("{story_id}:t{}", self.table);
                self.table += 1;
                Some(id)
            }
            _ => {
                let id = format!("{story_id}:sdt{}", self.sdt);
                self.sdt += 1;
                Some(id)
            }
        }
    }
}

/// A field embed's data when it may span paragraphs.
fn spanning_field_data(payload: &JsonObject, depth: usize) -> Option<Value> {
    payload
        .get("fieldData")
        .and_then(Value::as_str)
        .filter(|data| data.contains("\"block"))
        .and_then(|data| docx_parse::json::reparse_scanned_model(data, depth).ok())
}

/// How many story blocks a field's structured code or result spans after the field's paragraph:
/// its count, or the number of copies of those blocks a model holding them carries. `Some(None)`
/// when it does not span paragraphs, `None` when its count is not a block count.
fn part_block_count(data: &Value, key: &str) -> Option<Option<usize>> {
    let part = field(Some(data), key);
    let copies = field(part, "blocks").and_then(Value::as_array);
    match field(part, "blockCount").filter(|count| !count.is_null()) {
        Some(count) => count
            .as_u64()
            .and_then(|count| usize::try_from(count).ok())
            .map(Some),
        None => Some(copies.map(Vec::len)),
    }
}

/// The story blocks a field's structured code and result span after the field's paragraph at
/// `owner`, checked against `blocks`: `None` when neither spans paragraphs, a count is not a
/// block count, or the span runs past the story.
fn field_spans(data: &Value, blocks: &[Value], owner: usize) -> Option<(usize, usize)> {
    let code = part_block_count(data, "structuredCode")?;
    let result = part_block_count(data, "structuredResult")?;
    if code.is_none() && result.is_none() {
        return None;
    }
    let (code, result) = (code.unwrap_or(0), result.unwrap_or(0));
    let end = owner
        .checked_add(1)?
        .checked_add(code)?
        .checked_add(result)?;
    (end <= blocks.len()).then_some((code, result))
}

/// The sequences of SEQ fields in the story blocks the fields of a paragraph span.
fn spanned_sequence_names(
    units: &[InlineUnit],
    blocks: &[Value],
    owner: usize,
    depth: usize,
) -> Vec<String> {
    let mut names = Vec::new();
    for unit in units {
        let UnitContent::Embed { kind, payload } = &unit.content else {
            continue;
        };
        if kind.as_str() != "field" {
            continue;
        }
        let Some((code, result)) =
            spanning_field_data(payload, depth).and_then(|data| field_spans(&data, blocks, owner))
        else {
            continue;
        };
        for block in &blocks[owner + 1..owner + 1 + code + result] {
            names.extend(nested_sequence_names(block));
        }
    }
    names
}

/// Where the story blocks a suppressed field's cached result spans start, and how many it spans.
fn cached_result_blocks(data: &Value, blocks: &[Value], owner: usize) -> Option<(usize, usize)> {
    let (code, count) = field_spans(data, blocks, owner)?;
    let start = owner + 1 + code;
    let last = blocks.get(start + count.checked_sub(1)?)?;
    let empty_paragraph = string(field(Some(last), "type")) == Some("paragraph")
        && array(field(Some(last), "content")).is_empty();
    empty_paragraph.then_some((start, count))
}

/// Binds each suppressed field to the story blocks its cached result spans.
fn bind_field_result_blocks(
    units: &mut [InlineUnit],
    story_id: &str,
    blocks: &[Value],
    owner: usize,
    after_owner: BlockCursor,
    table_ids: &mut BTreeMap<usize, String>,
    depth: usize,
) {
    for unit in units {
        let UnitContent::Embed { kind, payload } = &mut unit.content else {
            continue;
        };
        // `instruction` is the key the render side suppresses on.
        if kind.as_str() != "field"
            || !numeric_field_instruction(
                payload
                    .get("instruction")
                    .and_then(Value::as_str)
                    .unwrap_or_default(),
            )
        {
            continue;
        }
        let Some((start, count)) = spanning_field_data(payload, depth)
            .and_then(|data| cached_result_blocks(&data, blocks, owner))
        else {
            continue;
        };
        let mut cursor = after_owner;
        let mut ids = Vec::with_capacity(count);
        for (offset, block) in blocks[owner + 1..start + count].iter().enumerate() {
            let index = owner + 1 + offset;
            let is_table = string(field(Some(block), "type")) == Some("table");
            let Some(id) = cursor.take(story_id, block).filter(|_| index >= start) else {
                continue;
            };
            if is_table {
                table_ids.insert(index, id.clone());
            }
            ids.push(Value::String(id));
        }
        if ids.is_empty() {
            continue;
        }
        payload.insert("fieldResultBlocks".to_owned(), Value::Array(ids));
    }
}

/// Binds each field whose code runs past its paragraph's mark to the paragraph that paragraph
/// joins (`fieldCodeTarget`) and the paragraphs in between whose marks the code hides
/// (`fieldCodeMarks`), with the fields each of those holds (`fieldCodeFields`). Word shows the
/// field's paragraph and the target, the paragraph holding the field's separator or, when the
/// field ends within its code, its code's last paragraph, as one paragraph. Tables among those
/// blocks leave the field unbound.
fn bind_field_code_blocks(
    units: &mut [InlineUnit],
    story_id: &str,
    blocks: &[Value],
    owner: usize,
    after_owner: BlockCursor,
    depth: usize,
) {
    for unit in units {
        let UnitContent::Embed { kind, payload } = &mut unit.content else {
            continue;
        };
        if kind.as_str() != "field" {
            continue;
        }
        let Some((code, result)) =
            spanning_field_data(payload, depth).and_then(|data| field_spans(&data, blocks, owner))
        else {
            continue;
        };
        let hidden = match (code, result > 0) {
            (0, true)
                if blocks
                    .get(owner + 1)
                    .is_some_and(opens_with_field_separator) =>
            {
                0
            }
            (0, _) => continue,
            (code, true) => code,
            (code, false) => code - 1,
        };
        let Some(joined) = blocks.get(owner + 1..owner + 1 + hidden + 1) else {
            continue;
        };
        if joined
            .iter()
            .any(|block| string(field(Some(block), "type")) != Some("paragraph"))
        {
            continue;
        }
        let mut cursor = after_owner;
        let mut ids: Vec<Value> = joined
            .iter()
            .filter_map(|block| cursor.take(story_id, block))
            .map(Value::String)
            .collect();
        let Some(target) = ids.pop() else {
            continue;
        };
        let fields = joined[..ids.len()]
            .iter()
            .map(|block| {
                let mut found = Vec::new();
                if let Some(content) = field(Some(block), "content") {
                    crate::bridge::nested_code_fields(content, &mut found);
                }
                let found = found
                    .into_iter()
                    .map(|(kind, instruction)| Value::from(vec![kind, instruction]));
                Value::Array(found.collect())
            })
            .collect();
        payload.insert("fieldCodeMarks".to_owned(), Value::Array(ids));
        payload.insert("fieldCodeTarget".to_owned(), target);
        payload.insert("fieldCodeFields".to_owned(), Value::Array(fields));
    }
}

/// Records, for each spanning field, the ids of the story blocks its span covers, raw blocks
/// aside (`fieldSpanBlocks`).
fn record_field_span_blocks(
    units: &mut [InlineUnit],
    story_id: &str,
    blocks: &[Value],
    owner: usize,
    after_owner: BlockCursor,
    depth: usize,
) {
    for unit in units {
        let UnitContent::Embed { kind, payload } = &mut unit.content else {
            continue;
        };
        if kind.as_str() != "field" {
            continue;
        }
        let Some((code, result)) =
            spanning_field_data(payload, depth).and_then(|data| field_spans(&data, blocks, owner))
        else {
            continue;
        };
        let mut cursor = after_owner;
        let ids: Vec<Value> = blocks[owner + 1..owner + 1 + code + result]
            .iter()
            .filter_map(|block| cursor.take(story_id, block))
            .map(Value::String)
            .collect();
        if !ids.is_empty() {
            payload.insert("fieldSpanBlocks".to_owned(), Value::Array(ids));
        }
    }
}

/// Whether a paragraph holds, outside any field of its own, the separator of a field that began
/// before it.
fn opens_with_field_separator(block: &Value) -> bool {
    array(field(Some(block), "content")).iter().any(|content| {
        string(field(Some(content), "type")) == Some("run")
            && array(field(Some(content), "content")).iter().any(|item| {
                string(field(Some(item), "type")) == Some("fieldChar")
                    && string(field(Some(item), "charType")) == Some("separate")
            })
    })
}

fn add_comment_coverage(plan: &mut StoryPlan) {
    let add_range =
        |coverage: &mut Vec<(String, Vec<(u32, u32)>)>, id: &str, start: u32, end: u32| {
            if end <= start {
                return;
            }
            let ranges = &mut coverage.iter_mut().find(|(key, _)| key == id).unwrap().1;
            if let Some(previous) = ranges.last_mut()
                && previous.1 == start
            {
                previous.1 = end;
            } else {
                ranges.push((start, end));
            }
        };
    let mut offset = 0u32;
    let mut open: Vec<(String, u32, Option<u32>)> = Vec::new();
    let mut marks = plan.comment_marks.iter().peekable();
    for unit_index in 0..=plan.units.len() {
        while marks.peek().is_some_and(|mark| mark.unit == unit_index) {
            let mark = marks.next().unwrap();
            if mark.start {
                if open.iter().any(|(id, _, _)| id == &mark.id) {
                    continue;
                }
                if !plan.comment_coverage.iter().any(|(id, _)| id == &mark.id) {
                    plan.comment_coverage.push((mark.id.clone(), Vec::new()));
                }
                open.push((mark.id.clone(), offset, None));
            } else if let Some(index) = open.iter().position(|(id, _, _)| id == &mark.id) {
                let (id, start, _) = open.remove(index);
                add_range(&mut plan.comment_coverage, &id, start, offset);
            }
        }
        if let Some(unit) = plan.units.get(unit_index) {
            if matches!(&unit.content, UnitContent::Embed { kind, .. } if kind == "pilcrow") {
                for (_, _, paragraph_end) in &mut open {
                    paragraph_end.get_or_insert(offset);
                }
            }
            offset += unit_width(unit);
        }
    }
    for (id, start, paragraph_end) in open {
        add_range(
            &mut plan.comment_coverage,
            &id,
            start,
            paragraph_end.unwrap_or(offset),
        );
    }
    plan.comment_coverage
        .retain(|(_, ranges)| !ranges.is_empty());
}

/// For each row of `table`, the source index of every cell seeding keeps as a cell story.
pub(crate) fn source_cells(table: &Value) -> Vec<Vec<usize>> {
    let spans = calculate_row_spans(table);
    array(field(Some(table), "rows"))
        .iter()
        .enumerate()
        .map(|(row_index, row)| {
            let mut column = row_grid_before(row);
            array(field(Some(row), "cells"))
                .iter()
                .enumerate()
                .filter_map(|(index, cell)| {
                    let start = column;
                    column = column.saturating_add(cell_grid_span(cell));
                    (!spans
                        .get(&(row_index, start))
                        .is_some_and(|(_, skipped)| *skipped))
                    .then_some(index)
                })
                .collect()
        })
        .collect()
}

fn unit_width(unit: &InlineUnit) -> u32 {
    match &unit.content {
        UnitContent::Text(text) => utf16_len(text),
        UnitContent::Embed { .. } => 1,
    }
}

/// Whether a source block subtree holds any text or drawing.
fn has_content(value: &Value) -> bool {
    match value {
        Value::Object(object) => match string(object.get("type")) {
            Some("text") => string(object.get("text")).is_some_and(|text| !text.is_empty()),
            Some("drawing" | "shape" | "chart" | "opaqueDrawing" | "mathEquation") => true,
            _ => object.values().any(has_content),
        },
        Value::Array(values) => values.iter().any(has_content),
        _ => false,
    }
}

/// Where each source cell of `table` sits on its grid, with the cell story seeding made for it.
fn table_layout(table: &Value, story_id: &str, table_index: usize) -> TableLayout {
    let sources = source_cells(table);
    let count = |value: Option<&Value>, default: f64| {
        number(value)
            .filter(|value| value.is_finite())
            .unwrap_or(default)
            .clamp(0.0, f64::from(u16::MAX)) as u32
    };
    let mut grid_columns = array(field(Some(table), "columnWidths")).len() as u32;
    let rows = array(field(Some(table), "rows"))
        .iter()
        .enumerate()
        .map(|(row_index, row)| {
            let formatting = field(Some(row), "formatting");
            let grid_before = count(field(formatting, "gridBefore"), 0.0);
            let grid_after = count(field(formatting, "gridAfter"), 0.0);
            let mut column = grid_before;
            let cells = array(field(Some(row), "cells"))
                .iter()
                .enumerate()
                .map(|(index, cell)| {
                    let formatting = field(Some(cell), "formatting");
                    let span = count(field(formatting, "gridSpan"), 1.0).max(1);
                    let story = sources
                        .get(row_index)
                        .and_then(|kept| kept.binary_search(&index).ok())
                        .map(|projected| {
                            table_cell_story_id(story_id, table_index, row_index, projected)
                        });
                    let layout = CellLayout {
                        column,
                        span,
                        merge: match string(field(formatting, "vMerge")) {
                            Some("restart") => SourceMerge::Restart,
                            Some("continue") => SourceMerge::Continue,
                            _ => SourceMerge::None,
                        },
                        story,
                        content: has_content(field(Some(cell), "content").unwrap_or(&Value::Null)),
                    };
                    column = column.saturating_add(span);
                    layout
                })
                .collect();
            grid_columns = grid_columns.max(column.saturating_add(grid_after));
            RowLayout {
                grid_before,
                grid_after,
                cells,
            }
        })
        .collect();
    TableLayout { grid_columns, rows }
}

pub(crate) fn validate_peer_blocks(blocks: &[Value]) -> Result<(), String> {
    let mut pending: Vec<&Value> = blocks.iter().collect();
    while let Some(value) = pending.pop() {
        match value {
            Value::Object(object) => {
                if string(object.get("type")) == Some("table") {
                    for row in array(object.get("rows")) {
                        let mut column = 0usize;
                        for cell in array(field(Some(row), "cells")) {
                            let span = number(field(field(Some(cell), "formatting"), "gridSpan"))
                                .unwrap_or(1.0) as usize;
                            column = column
                                .checked_add(span)
                                .ok_or("source table column overflow")?;
                        }
                    }
                    table_layout(value, "peer", 0).validate_peer_metadata()?;
                }
                pending.extend(object.values());
            }
            Value::Array(values) => pending.extend(values),
            _ => {}
        }
    }
    Ok(())
}

/// Records the revision identity of every move below `value`.
fn record_moves(value: &Value, moves: &mut HashSet<String>) {
    match value {
        Value::Object(object) => {
            if let Some(kind @ ("moveFrom" | "moveTo")) = string(object.get("type")) {
                let revision = tracked_revision(value);
                moves.insert(crate::structured::source::move_key(
                    kind == "moveTo",
                    revision.id.as_deref().unwrap_or_default(),
                    revision.author.as_deref().unwrap_or_default(),
                    revision.date.as_deref().unwrap_or_default(),
                ));
            }
            for child in object.values() {
                record_moves(child, moves);
            }
        }
        Value::Array(values) => {
            for child in values {
                record_moves(child, moves);
            }
        }
        _ => {}
    }
}

/// Records where a paragraph's page and column breaks sat, and which break embeds seeding moved
/// out of the paragraph stand for them. `embeds` are the story indices of those embeds, in order.
fn record_breaks(
    context: &mut LoweringContext,
    paragraph: &Value,
    story_id: &str,
    para_id: &str,
    breaks: Vec<FlowBreak>,
    embeds: Vec<u32>,
) {
    let tokens = paragraph_tokens(paragraph);
    let expected = tokens
        .iter()
        .filter(|token| matches!(**token, "pageBreak" | "columnBreak"))
        .count();
    if breaks.len() != expected || breaks.is_empty() {
        return;
    }
    let leading = tokens.first() == Some(&"pageBreak") && tokens.contains(&"visible");
    let mut embeds = embeds.into_iter();
    for (index, found) in breaks.into_iter().enumerate() {
        let witness = if index == 0 && leading {
            Witness::Leading
        } else {
            match embeds.next() {
                Some(unit) => {
                    context.provenance.relocated.push(Relocated {
                        pin: Pin::new(story_id, unit),
                        para_id: para_id.to_owned(),
                    });
                    Witness::Embed(context.provenance.relocated.len() - 1)
                }
                None => Witness::Invisible,
            }
        };
        if found.place == BreakPlace::Field {
            continue;
        }
        context.provenance.inline.push(InlineRecord {
            pin: Pin::new(story_id, found.unit as u32),
            para_id: para_id.to_owned(),
            in_control: found.place == BreakPlace::Control,
            control_offset: found.control_offset,
            content: InlineSource::Break {
                kind: found.kind,
                revision: found.revision,
            },
            witness,
            follows: found.neighbour,
        });
    }
}

fn visit_story(
    context: &mut LoweringContext,
    story_id: String,
    source_blocks: &[Value],
    options: StoryOptions,
) {
    if context.styles.table_paragraph_formatting.is_some()
        || context.styles.table_run_formatting.is_some()
    {
        context.source.patch_table_styles.insert(
            story_id.clone(),
            (
                context.styles.table_paragraph_formatting.clone(),
                context.styles.table_run_formatting.clone(),
            ),
        );
    }
    let plan_index = context.plans.len();
    context.plans.push(StoryPlan {
        story_id: story_id.clone(),
        units: Vec::new(),
        comment_marks: Vec::new(),
        raw_marks: Vec::new(),
        comment_coverage: Vec::new(),
        measured: (0, 0),
    });
    let empty_story;
    let source = !source_blocks.is_empty();
    let blocks = if source_blocks.is_empty() {
        empty_story = [json!({ "type": "paragraph", "content": [] })];
        &empty_story[..]
    } else {
        source_blocks
    };
    let mut cursor = BlockCursor::default();
    let mut result_table_ids = BTreeMap::new();
    let mut last_kind = None;
    let mut block_order = Vec::new();
    let mut source_order = Vec::new();
    for (block_index, block) in blocks.iter().enumerate() {
        ooxml_opc::progress::tick();
        let position = cursor;
        let Some(block_id) = cursor.take(&story_id, block) else {
            let xml = string(field(Some(block), "xml")).unwrap_or_default();
            block_order.push(
                if matches!(
                    crate::structured::source::element_name(xml).as_str(),
                    "w:bookmarkStart" | "w:bookmarkEnd"
                ) {
                    SourceBlock::Bookmark
                } else {
                    SourceBlock::Raw
                },
            );
            source_order.push(None);
            let raws = context
                .provenance
                .raw_blocks
                .entry(story_id.clone())
                .or_default();
            raws.push(crate::structured::source::element_name(xml));
            let index = raws.len() - 1;
            if let Some(steps) = context.locators.get(&story_id) {
                let mut steps = steps.clone();
                steps.push(Step::Block(block_index));
                context.provenance.raw_sources.push(RawSource {
                    story: story_id.clone(),
                    index,
                    steps,
                    xml: xml.to_owned(),
                });
            }
            continue;
        };
        let kind = string(field(Some(block), "type")).unwrap_or_default();
        source_order.push(Some(block_id.clone()));
        block_order.push(
            if kind == "paragraph"
                && string(field(Some(block), "paraId")).is_some_and(|id| !id.is_empty())
            {
                SourceBlock::Anchor(block_id.clone())
            } else {
                SourceBlock::Other
            },
        );
        match kind {
            "paragraph" => {
                context
                    .provenance
                    .paragraph_sources
                    .entry(story_id.clone())
                    .or_default()
                    .push((!source_blocks.is_empty()).then_some(block_index));
                if has_run_property_changes(field(Some(block), "content").unwrap_or(&Value::Null)) {
                    context
                        .source
                        .run_revisions
                        .insert((story_id.clone(), block_id.clone()));
                }
                record_moves(block, &mut context.provenance.moves);
                let (leading_breaks, trailing_breaks) = paragraph_flow_breaks(block);
                let mut embeds = Vec::new();
                if options.include_page_breaks {
                    for kind in leading_breaks {
                        embeds.push(context.plans[plan_index].width());
                        context.plans[plan_index].units.push(embed_unit(
                            kind,
                            JsonObject::new(),
                            &[],
                            1,
                        ));
                    }
                }
                let ParagraphUnits {
                    mut units,
                    unit_counts,
                    comment_marks,
                    raw_marks,
                    mut ppr,
                    omitted,
                    mut breaks,
                    opaque_sequences,
                } = paragraph_units(block, &context.styles, None, &context.source_json);
                if ppr.contains_key("numPr") && !ppr.contains_key("_originalRunBoundaries") {
                    let runs = units
                        .iter()
                        .map(|unit| {
                            json!({
                                "text": unit_story_text(unit),
                                "formatting": unit.direct_formatting.as_deref(),
                                "formatsRun": matches!(&unit.content, UnitContent::Text(_))
                                    || matches!(&unit.content, UnitContent::Embed { kind, .. } if kind == "noteRef")
                            })
                        })
                        .collect();
                    context
                        .source
                        .restyle_runs
                        .insert((story_id.clone(), block_id.clone()), runs);
                }
                context.opaque_sequences.extend(opaque_sequences);
                let base = context.plans[plan_index].width();
                let offsets: Vec<u32> = std::iter::once(0)
                    .chain(units.iter().scan(0, |width, unit| {
                        *width += unit_width(unit);
                        Some(*width)
                    }))
                    .collect();
                let end = offsets.last().copied().unwrap_or_default();
                if docx_parse::xml::reads_fields_in_changes() {
                    for found in &mut breaks {
                        found.neighbour = neighbour_change(found, &units, &ppr);
                    }
                }
                for omission in omitted {
                    let at = offsets.get(omission.unit).copied().unwrap_or(end);
                    context.provenance.inline.push(InlineRecord {
                        pin: Pin::new(&story_id, base + at),
                        para_id: block_id.clone(),
                        in_control: omission.in_control,
                        control_offset: None,
                        content: InlineSource::Omitted {
                            element: omission.element,
                        },
                        witness: Witness::Invisible,
                        follows: None,
                    });
                }
                let source_para_id = string(field(Some(block), "paraId"))
                    .filter(|value| source && !value.is_empty())
                    .map(str::to_owned);
                if let Some(id) = &source_para_id {
                    ppr.insert(SOURCE_PARA_ID.to_owned(), Value::String(id.clone()));
                }
                if !source {
                    ppr.insert(PARA_ORIGIN.to_owned(), Value::String(SYNTHETIC.to_owned()));
                }
                ppr.insert("paraId".to_owned(), Value::String(block_id.clone()));
                context.paragraphs.push(SeededParagraph {
                    root: context.root.clone(),
                    key: block_id.clone(),
                    source_para_id,
                    ordinal: number(field(Some(block), SOURCE_ORDINAL))
                        .map(|ordinal| ordinal as u32),
                    source,
                });
                context.opaque_sequences.extend(spanned_sequence_names(
                    &units,
                    blocks,
                    block_index,
                    context.package_depth,
                ));
                bind_field_result_blocks(
                    &mut units,
                    &story_id,
                    blocks,
                    block_index,
                    cursor,
                    &mut result_table_ids,
                    context.package_depth,
                );
                bind_field_code_blocks(
                    &mut units,
                    &story_id,
                    blocks,
                    block_index,
                    cursor,
                    context.package_depth,
                );
                record_field_span_blocks(
                    &mut units,
                    &story_id,
                    blocks,
                    block_index,
                    cursor,
                    context.package_depth,
                );
                if story_id == "body" && source {
                    let retained = RETAINED_PARAGRAPH_PROPERTIES
                        .into_iter()
                        .filter_map(|key| {
                            let value = ppr.get(key).filter(|value| !value.is_null())?;
                            Some((key.to_owned(), any_from_value(value.clone()).ok()?))
                        })
                        .collect::<BTreeMap<_, _>>();
                    if !retained.is_empty() {
                        context
                            .source
                            .body_paragraph_properties
                            .insert(block_id.clone(), retained);
                    }
                    record_body_inline_slots(
                        &mut context.source,
                        &block_id,
                        block,
                        base,
                        &offsets,
                        &unit_counts,
                        &units,
                    );
                }
                let unit_base = context.plans[plan_index].units.len();
                context.plans[plan_index]
                    .comment_marks
                    .extend(comment_marks.into_iter().map(|mark| CommentMark {
                        unit: unit_base + mark.unit,
                        ..mark
                    }));
                context.plans[plan_index]
                    .raw_marks
                    .extend(raw_marks.into_iter().map(|mark| RawMark {
                        unit: unit_base + mark.unit,
                        ..mark
                    }));
                context.plans[plan_index].units.extend(units);
                context.plans[plan_index]
                    .units
                    .push(embed_unit("pilcrow", ppr, &[], 1));
                if options.include_page_breaks {
                    for kind in trailing_breaks {
                        embeds.push(context.plans[plan_index].width());
                        context.plans[plan_index].units.push(embed_unit(
                            kind,
                            JsonObject::new(),
                            &[],
                            1,
                        ));
                    }
                }
                let breaks: Option<Vec<FlowBreak>> = breaks
                    .into_iter()
                    .map(|found| {
                        Some(FlowBreak {
                            unit: (base + offsets.get(found.unit)?) as usize,
                            ..found
                        })
                    })
                    .collect();
                record_breaks(
                    context,
                    block,
                    &story_id,
                    &block_id,
                    breaks.unwrap_or_default(),
                    embeds,
                );
                last_kind = Some("paragraph");
            }
            "table" => {
                let current_table = position.table;
                context.provenance.tables.insert(
                    format!("{story_id}:t{current_table}"),
                    table_layout(block, &story_id, current_table),
                );
                let ProjectedTable {
                    mut attrs,
                    mut rows,
                } = project_table(
                    block,
                    &context.styles,
                    context.theme.as_ref(),
                    context.compatibility_mode,
                );
                let cell_story =
                    &|row, cell| table_cell_story_id(&story_id, current_table, row, cell);
                let mut cells = rows.iter().flat_map(|row| &row.cells);
                let shape = cells.any(|cell| cell.last_line.is_some()).then(|| {
                    table_shape(rows.iter().enumerate().map(|(row, cells)| {
                        cells.cells.iter().enumerate().map(move |(cell, seeded)| {
                            let span = |key| seeded.attrs.get(key).and_then(Value::as_f64);
                            (cell_story(row, cell), ["colspan", "rowspan"].map(span))
                        })
                    }))
                });
                let payload_rows = rows
                    .iter_mut()
                    .enumerate()
                    .map(|(row_index, row)| {
                        let cells = row
                            .cells
                            .iter_mut()
                            .enumerate()
                            .map(|(cell_index, cell)| {
                                Value::Object(Map::from_iter([
                                    (
                                        "tcPr".to_owned(),
                                        Value::Object(
                                            std::mem::take(&mut cell.attrs).into_iter().collect(),
                                        ),
                                    ),
                                    (
                                        "story".to_owned(),
                                        Value::String(table_cell_story_id(
                                            &story_id,
                                            current_table,
                                            row_index,
                                            cell_index,
                                        )),
                                    ),
                                ]))
                            })
                            .collect();
                        Value::Object(Map::from_iter([
                            (
                                "trPr".to_owned(),
                                Value::Object(std::mem::take(&mut row.attrs).into_iter().collect()),
                            ),
                            ("cells".to_owned(), Value::Array(cells)),
                        ]))
                    })
                    .collect();
                let mut grid = match attrs.remove("columnWidths") {
                    Some(Value::Array(grid)) => grid,
                    _ => Vec::new(),
                };
                let tbl_pr = structural_attrs(attrs, &[]);
                grid.iter_mut().for_each(drop_nulls_in_place);
                let mut payload = JsonObject::from([
                    (
                        "tblPr".to_owned(),
                        Value::Object(tbl_pr.into_iter().collect()),
                    ),
                    ("grid".to_owned(), Value::Array(grid)),
                    ("rows".to_owned(), Value::Array(payload_rows)),
                ]);
                payload.values_mut().for_each(drop_nulls_in_place);
                if let Some(id) = result_table_ids.remove(&block_index) {
                    payload.insert("blockId".to_owned(), Value::String(id));
                }
                context.plans[plan_index]
                    .units
                    .push(embed_unit("table", payload, &[], 1));
                let previous_table_state = context.styles.set_table_paragraph_formatting(None);
                let previous_run_state = context.styles.set_table_run_formatting(None);
                let sources = source_cells(block);
                for (row_index, row) in rows.into_iter().enumerate() {
                    for (cell_index, cell) in row.cells.into_iter().enumerate() {
                        if let (Some(line), Some(shape)) = (cell.last_line, shape) {
                            let line = MergedLine { shape, ..line };
                            let story = cell_story(row_index, cell_index);
                            context.source.merged_lines.insert(story, line);
                        }
                        context
                            .styles
                            .set_table_paragraph_formatting(cell.paragraph_formatting);
                        context.styles.set_table_run_formatting(cell.run_formatting);
                        let source_cell = sources
                            .get(row_index)
                            .and_then(|cells| cells.get(cell_index))
                            .copied();
                        let source = array(field(Some(block), "rows"))
                            .get(row_index)
                            .zip(source_cell)
                            .and_then(|(row, cell)| array(field(Some(row), "cells")).get(cell));
                        if boolean(field(field(source, "formatting"), "noWrap")) == Some(false) {
                            context.source.no_wrap_off.insert(table_cell_story_id(
                                &story_id,
                                current_table,
                                row_index,
                                cell_index,
                            ));
                        }
                        if let (Some(steps), Some(source_cell)) =
                            (context.locators.get(&story_id), source_cell)
                        {
                            let mut steps = steps.clone();
                            steps.extend([
                                Step::Block(block_index),
                                Step::Row(row_index),
                                Step::Cell(source_cell),
                            ]);
                            context.locators.insert(
                                table_cell_story_id(
                                    &story_id,
                                    current_table,
                                    row_index,
                                    cell_index,
                                ),
                                steps,
                            );
                        }
                        visit_story(
                            context,
                            table_cell_story_id(&story_id, current_table, row_index, cell_index),
                            &cell.content,
                            StoryOptions {
                                include_page_breaks: false,
                                append_body_tail: false,
                                seed_comments: options.seed_comments,
                            },
                        );
                    }
                }
                context
                    .styles
                    .restore_table_paragraph_formatting(previous_table_state);
                context.styles.set_table_run_formatting(previous_run_state);
                last_kind = Some("table");
            }
            _ => {
                let child_story = block_id;
                let mut properties = sdt_properties_attrs(
                    field(Some(block), "properties").unwrap_or(&Value::Null),
                    &context.source_json,
                );
                properties.insert("story".to_owned(), Value::String(child_story.clone()));
                context.plans[plan_index]
                    .units
                    .push(embed_unit("blockSdt", properties, &[], 1));
                if let Some(steps) = context.locators.get(&story_id) {
                    let mut steps = steps.clone();
                    steps.extend([Step::Block(block_index), Step::Content]);
                    context.locators.insert(child_story.clone(), steps);
                }
                visit_story(
                    context,
                    child_story,
                    array(field(Some(block), "content")),
                    StoryOptions {
                        include_page_breaks: options.include_page_breaks,
                        append_body_tail: false,
                        seed_comments: options.seed_comments,
                    },
                );
                last_kind = Some("blockSdt");
            }
        }
    }
    if block_order
        .iter()
        .any(|block| matches!(block, SourceBlock::Raw | SourceBlock::Bookmark))
    {
        context.source.blocks.insert(story_id.clone(), block_order);
        context
            .provenance
            .block_order
            .insert(story_id.clone(), source_order);
    }

    if options.append_body_tail && matches!(last_kind, Some("table" | "blockSdt")) {
        context
            .provenance
            .paragraph_sources
            .entry(story_id.clone())
            .or_default()
            .push(None);
        let key = format!("{story_id}:p{}", cursor.paragraph);
        context.plans[plan_index].units.push(embed_unit(
            "pilcrow",
            map_from_value(json!({
                "hangingIndent": false,
                "paraId": key,
                (PARA_ORIGIN): SYNTHETIC
            })),
            &[],
            1,
        ));
        context.paragraphs.push(SeededParagraph {
            root: context.root.clone(),
            key,
            source_para_id: None,
            ordinal: None,
            source: false,
        });
    }
    if options.seed_comments {
        add_comment_coverage(&mut context.plans[plan_index]);
    }
}

fn record_body_inline_slots(
    source: &mut SourceStructure,
    paragraph: &str,
    block: &Value,
    base: u32,
    offsets: &[u32],
    counts: &[usize],
    units: &[InlineUnit],
) {
    let mut slots = BTreeMap::new();
    let mut start = 0;
    for (node, (content, &count)) in array(field(Some(block), "content"))
        .iter()
        .zip(counts)
        .enumerate()
    {
        match string(field(Some(content), "type")) {
            Some("run") => {
                let mut offset = base + offsets[start];
                let mut unit = start;
                for (child, item) in array(field(Some(content), "content")).iter().enumerate() {
                    let width = run_content_width(item);
                    if width == 1
                        && matches!(
                            string(field(Some(item), "type")),
                            Some("tab" | "break" | "footnoteRef" | "endnoteRef")
                        )
                        && let Some(unit) = units.get(unit)
                        && let Ok(attributes) = payload(unit.attrs.clone())
                    {
                        slots.insert(
                            offset,
                            BodyInlineSlot {
                                node,
                                run_item: Some(child),
                                field_payload: None,
                                attributes: attributes.into_iter().collect(),
                            },
                        );
                    }
                    offset += width;
                    unit += run_content_unit_count(item);
                }
            }
            Some("simpleField" | "complexField") if count > 0 => {
                let owner = start + count - 1;
                if let UnitContent::Embed {
                    kind,
                    payload: values,
                } = &units[owner].content
                    && kind == "field"
                    && let Ok(values) = payload(values.clone())
                    && let Ok(attributes) = payload(units[owner].attrs.clone())
                {
                    slots.insert(
                        base + offsets[owner],
                        BodyInlineSlot {
                            node,
                            run_item: None,
                            field_payload: Some(values.into_iter().collect()),
                            attributes: attributes.into_iter().collect(),
                        },
                    );
                }
            }
            _ => {}
        }
        start += count;
    }
    if !slots.is_empty() {
        source.body_inline_slots.insert(paragraph.to_owned(), slots);
    }
}

fn collect_font_entry(key: &str, value: &Value, fonts: &mut BTreeSet<String>) {
    if matches!(
        key,
        "fontFamily" | "listMarkerFontFamily" | "markerFontFamily"
    ) {
        match value {
            Value::String(name) if !name.trim().is_empty() => {
                fonts.insert(name.trim().to_owned());
            }
            Value::Object(slots) => {
                for key in ["ascii", "hAnsi", "eastAsia", "cs"] {
                    if let Some(name) = slots
                        .get(key)
                        .and_then(Value::as_str)
                        .filter(|name| !name.trim().is_empty())
                    {
                        fonts.insert(name.trim().to_owned());
                    }
                }
            }
            _ => {}
        }
    }
}

fn collect_fonts_from_value(value: &Value, fonts: &mut BTreeSet<String>) {
    match value {
        Value::Array(values) => {
            for value in values {
                collect_fonts_from_value(value, fonts);
            }
        }
        Value::Object(values) => {
            for (key, value) in values {
                collect_font_entry(key, value, fonts);
                collect_fonts_from_value(value, fonts);
            }
        }
        _ => {}
    }
}

fn condensed_face(font: &docx_parse::FontInfo) -> Option<&'static str> {
    let panose = font.panose1.as_deref()?.as_bytes();
    if panose.len() != 20
        || !panose.iter().all(u8::is_ascii_hexdigit)
        || &panose[..2] != b"02"
        || !matches!(&panose[6..8], b"06" | b"08")
        || !matches!(font.pitch.as_deref(), None | Some("variable" | "default"))
        || !matches!(font.charset.as_deref(), None | Some("00" | "01"))
    {
        return None;
    }
    match font.family.as_deref()? {
        "swiss" => Some("Calibri"),
        "roman" => Some("Cambria"),
        _ => None,
    }
}

fn has_font_metrics(name: &str) -> bool {
    let known = |family: &str| {
        ooxml_text::word_fonts::requested_line_metrics(family).is_some()
            || ooxml_text::family_metrics::family_metrics(family, false, false).is_some()
    };
    if known(name) {
        return true;
    }
    let mut words = name.split(|ch: char| ch.is_whitespace() || ch == '-');
    let weight = words.next_back().unwrap_or_default();
    let light = matches!(
        weight,
        "thin" | "hairline" | "extralight" | "ultralight" | "semilight" | "light" | "medium"
    );
    let heavy = matches!(
        weight,
        "semibold" | "black" | "heavy" | "extrabold" | "ultrabold" | "extrablack" | "ultra"
    );
    let base = words.filter(|word| !word.is_empty());
    (light || heavy) && known(&base.collect::<Vec<_>>().join(" "))
}

/// The families `font` may be drawn with, in order: those `w:altName` lists,
/// then the condensed one its typeface hints describe.
fn table_alternates(font: &docx_parse::FontInfo) -> Option<(String, Vec<String>)> {
    let name = font.name.trim();
    let key = name.to_lowercase();
    // A compound name such as `Garden,Bold` is painted under its first family.
    let compound = docx_layout::measure_blocks::css_primary_family(name) != name;
    if name.is_empty() || compound || name.contains('|') || has_font_metrics(&key) {
        return None;
    }
    let mut alternates: Vec<String> = Vec::new();
    for family in font
        .alt_name
        .iter()
        .flat_map(|names| names.split(','))
        .chain(condensed_face(font))
        .map(str::trim)
    {
        if !family.is_empty()
            && !family.contains('|')
            && !name.eq_ignore_ascii_case(family)
            && !alternates
                .iter()
                .any(|known| known.eq_ignore_ascii_case(family))
        {
            alternates.push(family.to_owned());
        }
    }
    (!alternates.is_empty()).then_some((key, alternates))
}

fn collect_font_table_fonts(envelope: &docx_parse::S9WireEnvelope, fonts: &mut BTreeSet<String>) {
    for font in &envelope.document.package.font_table.fonts {
        if !font.name.trim().is_empty() {
            fonts.insert(font.name.trim().to_owned());
        }
        if let Some(name) = font
            .alt_name
            .as_deref()
            .filter(|name| !name.trim().is_empty())
        {
            fonts.insert(name.trim().to_owned());
        }
    }
}

fn units_to_raw_ops(
    units: Vec<InlineUnit>,
    referenced_fonts: &mut BTreeSet<String>,
    mut script_fonts: Option<&mut ScriptFontUse>,
    shared: &mut SeedAttrs,
) -> Result<Vec<RawOp>, String> {
    let mut ops = vec![RawOp::Delete { index: 0, len: 1 }];
    let mut index = 0u32;
    let mut text = String::new();
    let mut attrs = JsonObject::new();
    let flush = |ops: &mut Vec<RawOp>,
                 index: &mut u32,
                 text: &mut String,
                 attrs: &mut JsonObject,
                 shared: &mut SeedAttrs|
     -> Result<(), String> {
        if text.is_empty() {
            return Ok(());
        }
        let inserted = std::mem::take(text);
        let len = utf16_len(&inserted);
        ops.push(RawOp::Insert {
            index: *index,
            text: inserted,
            attrs: shared.attrs(std::mem::take(attrs))?,
        });
        *index += len;
        Ok(())
    };
    for unit in units {
        ooxml_opc::progress::tick();
        if let Some(script_fonts) = script_fonts.as_deref_mut() {
            match &unit.content {
                UnitContent::Text(value) => script_fonts.text(value, &unit.attrs),
                UnitContent::Embed { payload, .. } => script_fonts.embed(payload, &unit.attrs),
            }
        }
        for (key, value) in &unit.attrs {
            collect_font_entry(key, value, referenced_fonts);
            collect_fonts_from_value(value, referenced_fonts);
        }
        if let UnitContent::Embed { payload, .. } = &unit.content {
            for (key, value) in payload {
                collect_font_entry(key, value, referenced_fonts);
                collect_fonts_from_value(value, referenced_fonts);
            }
        }
        match unit.content {
            UnitContent::Text(value) => {
                if text.is_empty() {
                    attrs = unit.attrs;
                } else if unit.attrs != attrs {
                    flush(&mut ops, &mut index, &mut text, &mut attrs, shared)?;
                    attrs = unit.attrs;
                }
                text.push_str(&value);
            }
            UnitContent::Embed {
                kind,
                payload: values,
            } => {
                flush(&mut ops, &mut index, &mut text, &mut attrs, shared)?;
                ops.push(RawOp::InsertEmbed {
                    index,
                    kind,
                    payload: shared.payload(values)?,
                    attrs: shared.attrs(unit.attrs)?,
                });
                index += 1;
            }
        }
    }
    flush(&mut ops, &mut index, &mut text, &mut attrs, shared)?;
    Ok(ops)
}

#[cfg(test)]
fn seed_plan(
    plan: StoryPlan,
    script_fonts: Option<&mut ScriptFontUse>,
) -> Result<(String, Vec<RawOp>, BTreeSet<String>), String> {
    seed_plan_sharing(plan, script_fonts, &mut SeedAttrs::default())
}

fn seed_plan_sharing(
    plan: StoryPlan,
    script_fonts: Option<&mut ScriptFontUse>,
    shared: &mut SeedAttrs,
) -> Result<(String, Vec<RawOp>, BTreeSet<String>), String> {
    let StoryPlan {
        story_id,
        units,
        raw_marks,
        comment_coverage,
        ..
    } = plan;
    let mut marks = Vec::with_capacity(raw_marks.len());
    let (mut offset, mut measured) = (0u32, 0usize);
    for (ordinal, mark) in raw_marks.into_iter().enumerate() {
        while measured < mark.unit.min(units.len()) {
            offset += unit_width(&units[measured]);
            measured += 1;
        }
        marks.push(RawOp::SetRawMark {
            id: format!("{story_id}#{ordinal}"),
            at: offset,
            assoc: mark.assoc,
            ordinal: ordinal as u32,
            xml: mark.xml,
        });
    }
    let mut referenced_fonts = BTreeSet::new();
    let mut ops = units_to_raw_ops(units, &mut referenced_fonts, script_fonts, shared)?;
    if !comment_coverage.is_empty() {
        ops.extend(
            comment_coverage
                .into_iter()
                .map(|(id, ranges)| RawOp::SetComment {
                    id,
                    ranges,
                    author: String::new(),
                    date: String::new(),
                    body: Any::Null,
                }),
        );
    }
    ops.extend(marks);
    Ok((story_id, ops, referenced_fonts))
}

fn entry_parts(entry: &Value) -> Option<(&str, &Value)> {
    let entry = entry.as_array()?;
    Some((entry.first()?.as_str()?, entry.get(1)?))
}

/// Parses a DOCX for editing, each paragraph carrying its source occurrence.
#[cfg(test)]
pub(crate) fn parse_docx_for_edit(bytes: &[u8]) -> Result<docx_parse::S9WireEnvelope, String> {
    parse_docx_package_with_digest(bytes, package_digest(bytes)).map(|(envelope, _)| envelope)
}

/// The SHA-256 of a whole package, hex encoded: the seed of its generated
/// IDs and the identity of its source index.
pub(crate) fn package_digest(bytes: &[u8]) -> String {
    format!("{:x}", crate::sha256::digest(bytes))
}

/// `digest` as a package digest: the lowercase hex form [`package_digest`] gives.
pub(crate) fn checked_package_digest(digest: &str) -> Result<String, String> {
    if digest.len() == 64
        && digest
            .bytes()
            .all(|byte| matches!(byte, b'0'..=b'9' | b'a'..=b'f'))
    {
        Ok(digest.to_owned())
    } else {
        Err("a package digest is 64 lowercase hex digits".to_owned())
    }
}

/// Parses a DOCX for editing with the inflated parts the identity index
/// reads. `digest` is its [`package_digest`], so the parser does not hash the
/// package again.
pub(crate) fn parse_docx_package_with_digest(
    bytes: &[u8],
    digest: String,
) -> Result<(docx_parse::S9WireEnvelope, Vec<(String, Vec<u8>)>), String> {
    parse_docx_package_with_digest_and_limits(bytes, digest, &docx_parse::ParseLimits::default())
        .map_err(|error| error.to_string())
}

pub(crate) fn parse_docx_package_with_digest_and_limits(
    bytes: &[u8],
    digest: String,
    limits: &docx_parse::ParseLimits,
) -> Result<(docx_parse::S9WireEnvelope, Vec<(String, Vec<u8>)>), docx_parse::ParseError> {
    docx_parse::parse_docx_s9_wire_parts_with_limits(
        bytes,
        docx_parse::S9ParseOptions {
            source_ordinals: true,
            determinism_seed: Some(digest),
            ..docx_parse::S9ParseOptions::default()
        },
        limits,
    )
}

/// [`parse_docx_package_with_digest`] leaving the media in the package: an
/// image names its part by a `media:{n}` token of the returned table.
#[cfg(test)]
pub(crate) fn parse_docx_package_with_media(
    bytes: PackageBytes,
    digest: String,
) -> Result<
    (
        docx_parse::S9WireEnvelope,
        Vec<(String, Vec<u8>)>,
        docx_parse::media::MediaTable,
        usize,
    ),
    String,
> {
    parse_docx_package_with_depth(bytes, digest, &docx_parse::ParseLimits::default())
        .map_err(|error| error.to_string())
}

pub(crate) fn parse_docx_package_with_depth(
    bytes: PackageBytes,
    digest: String,
    limits: &docx_parse::ParseLimits,
) -> Result<
    (
        docx_parse::S9WireEnvelope,
        Vec<(String, Vec<u8>)>,
        docx_parse::media::MediaTable,
        usize,
    ),
    docx_parse::ParseError,
> {
    docx_parse::s9::parse_docx_s9_wire_with_media_and_depth(
        bytes,
        docx_parse::S9ParseOptions {
            source_ordinals: true,
            determinism_seed: Some(digest),
            ..docx_parse::S9ParseOptions::default()
        },
        limits,
    )
}

/// [`parse_docx_for_edit`] plus the parts provenance resolves against.
pub(crate) fn parse_docx_with_parts(
    bytes: &[u8],
) -> Result<(docx_parse::S9WireEnvelope, SourceParts), String> {
    parse_docx_with_parts_scanned(bytes)
        .map(|(envelope, parts, _)| (envelope, parts))
        .map_err(|error| error.to_string())
}

pub(crate) fn parse_docx_with_parts_scanned(
    bytes: &[u8],
) -> Result<(docx_parse::S9WireEnvelope, SourceParts, usize), docx_parse::ParseError> {
    parse_docx_leading_blocks(bytes, |_| None)
        .map(|(envelope, parts, depth, _)| (envelope, parts, depth))
}

/// Where a body parsed in part ends.
pub(crate) struct BodyEnd {
    /// The id seeding gives the empty paragraph that stands for what follows.
    pub(crate) para_id: String,
    /// At most how many stream units the whole body takes.
    pub(crate) units: usize,
}

/// Parses the body in part when `leading` names how many of its blocks to parse and up to which
/// size.
#[allow(clippy::type_complexity)]
pub(crate) fn parse_docx_leading_blocks(
    bytes: &[u8],
    leading: impl FnOnce(&[(String, Vec<u8>)]) -> Option<(usize, usize)>,
) -> Result<
    (
        docx_parse::S9WireEnvelope,
        SourceParts,
        usize,
        Option<BodyEnd>,
    ),
    docx_parse::ParseError,
> {
    let (envelope, parts, depth, leading) = docx_parse::s9::parse_docx_s9_wire_parts_with_depth(
        bytes,
        docx_parse::S9ParseOptions::default(),
        &docx_parse::ParseLimits::default(),
        leading,
    )?;
    let end = leading.map(|(blocks, units)| {
        let paragraphs = envelope.document.package.document.content[..blocks]
            .iter()
            .filter(|block| matches!(block, docx_parse::BlockContent::Paragraph(_)))
            .count();
        BodyEnd {
            para_id: format!("body:p{paragraphs}"),
            units,
        }
    });
    let mut parts = SourceParts::new(parts);
    parts.scanned_depth = Some(depth);
    Ok((envelope, parts, depth, end))
}

type SourceRoot = (String, SourceStoryKind, Option<String>);

/// One package lowered into story plans, with what its identity index and structured reads
/// need.
struct LoweredDocx {
    context: LoweringContext,
    has_document_path: bool,
    shape_styles: Option<StyleResolver>,
    referenced_fonts: BTreeSet<String>,
    /// `None` for a seed whose caller does not report unused script fonts.
    script_fonts: Option<ScriptFontUse>,
    roots: Vec<SourceRoot>,
    relationships: Vec<(String, docx_parse::Relationship)>,
    read: ReadSource,
    preview_shape_sources: Option<crate::bridge::GroupPictureSources>,
}

/// Lowers `envelope`, resolving source provenance against `parts` when the package's parts are
/// at hand.
fn lower_docx(
    envelope: docx_parse::S9WireEnvelope,
    parts: Option<&SourceParts>,
    depth: usize,
) -> Result<LoweredDocx, String> {
    lower_docx_with(envelope, parts, None, true, depth)
}

/// [`lower_docx`], without the retained source JSON that only seeded payloads carry when
/// `payloads` is `false`.
fn resolve_seed_font_names(value: &mut Value, theme: &docx_parse::Theme) {
    let untouched = untouched_field_run(value);
    match value {
        Value::Array(values) => {
            for value in values {
                resolve_seed_font_names(value, theme);
            }
        }
        Value::Object(values) => {
            if let Some(fonts) = values.get_mut("fontFamily").and_then(Value::as_object_mut) {
                for (explicit, reference) in [
                    ("ascii", "asciiTheme"),
                    ("hAnsi", "hAnsiTheme"),
                    ("eastAsia", "eastAsiaTheme"),
                    ("cs", "csTheme"),
                ] {
                    if fonts
                        .get(explicit)
                        .and_then(Value::as_str)
                        .is_none_or(str::is_empty)
                        && let Some(reference) = fonts.get(reference).and_then(Value::as_str)
                    {
                        let name = docx_parse::resolve_theme_font_ref(Some(theme), reference);
                        fonts.insert(explicit.to_owned(), Value::String(name));
                    }
                }
            }
            for value in values.values_mut() {
                resolve_seed_font_names(value, theme);
            }
        }
        _ => {}
    }
    if untouched && let Some(digest) = kept_run_digest(value) {
        value["sourceRunDigest"] = Value::String(digest);
    }
}

/// The digest the writer compares a complex field's `sourceRunDigest` with, or `None` when
/// `field_json` is not a complex field.
pub fn field_run_digest(field_json: &str) -> Option<String> {
    let complex: docx_parse::ComplexField = docx_parse::json::read_model(field_json).ok()?;
    Some(docx_parse::field_run_digest(&complex))
}

/// The digest of `value` when it is a complex field that carries the run it was read from.
fn kept_run_digest(value: &Value) -> Option<String> {
    if string(field(Some(value), "type")) != Some("complexField")
        || field(Some(value), "sourceRunXml").is_none()
    {
        return None;
    }
    let complex: docx_parse::ComplexField = docx_parse::json::read_model_tree(value).ok()?;
    Some(docx_parse::field_run_digest(&complex))
}

/// Whether `value` is a complex field that still digests to the digest it was read with.
fn untouched_field_run(value: &Value) -> bool {
    let stored = string(field(Some(value), "sourceRunDigest"));
    stored.is_some() && kept_run_digest(value).as_deref() == stored
}

/// Whether `value` is a complex field object that carries a source run digest.
fn ordered_field_run(value: &OrderedValue) -> bool {
    let OrderedValue::Object(entries) = value else {
        return false;
    };
    let kind = entries.iter().find(|(key, _)| key == "type");
    matches!(kind, Some((_, OrderedValue::String(name))) if name == "complexField")
        && entries.iter().any(|(key, _)| key == "sourceRunDigest")
}

fn resolve_seed_ordered_fonts(value: &mut OrderedValue, theme: &docx_parse::Theme) {
    let untouched = ordered_field_run(value) && untouched_field_run(&value.value());
    match value {
        OrderedValue::Array(values) => {
            for value in values {
                resolve_seed_ordered_fonts(value, theme);
            }
        }
        OrderedValue::Object(values) => {
            for (key, value) in values {
                if key == "fontFamily" && matches!(value, OrderedValue::Object(_)) {
                    let mut wrapper = json!({ "fontFamily": value.value() });
                    resolve_seed_font_names(&mut wrapper, theme);
                    *value = serde_json::from_value(wrapper["fontFamily"].take())
                        .expect("font family remains valid JSON");
                    if let OrderedValue::Object(fonts) = value {
                        let order = [
                            "ascii",
                            "hAnsi",
                            "eastAsia",
                            "cs",
                            "asciiTheme",
                            "hAnsiTheme",
                            "eastAsiaTheme",
                            "csTheme",
                            "hint",
                        ];
                        fonts.sort_by_key(|(key, _)| {
                            order
                                .iter()
                                .position(|name| *name == key.as_str())
                                .unwrap_or(order.len())
                        });
                    }
                } else {
                    resolve_seed_ordered_fonts(value, theme);
                }
            }
        }
        _ => {}
    }
    if untouched
        && let Some(digest) = kept_run_digest(&value.value())
        && let OrderedValue::Object(entries) = value
        && let Some((_, stored)) = entries.iter_mut().find(|(key, _)| key == "sourceRunDigest")
    {
        *stored = OrderedValue::String(digest);
    }
}

fn lower_docx_with(
    mut envelope: docx_parse::S9WireEnvelope,
    parts: Option<&SourceParts>,
    preview_path: Option<&str>,
    payloads: bool,
    depth: usize,
) -> Result<LoweredDocx, String> {
    envelope.document.package.media_entries.clear();
    let relationships = envelope.document.package.relationship_entries.clone();
    let mut referenced_fonts = BTreeSet::new();
    collect_font_table_fonts(&envelope, &mut referenced_fonts);
    let alternates = envelope
        .document
        .package
        .font_table
        .fonts
        .iter()
        .filter_map(table_alternates)
        .collect();
    let mut script_fonts = ScriptFontUse::new(depth);
    script_fonts.font_table(&envelope.document.package.font_table.fonts);
    let mut parsed = serde_json::to_value(&envelope.document).map_err(|error| error.to_string())?;
    resolve_seed_font_names(&mut parsed, &envelope.document.package.theme);
    let opaque_total = opaque_xml_bytes(&parsed);
    if opaque_total > OPAQUE_SEED_BUDGET_BYTES {
        return Err(opaque_seed_budget_exceeded(opaque_total));
    }
    collect_fonts_from_value(&parsed, &mut referenced_fonts);
    let source_json = if payloads && needs_source_json(&parsed) {
        let serialized =
            serde_json::to_string(&envelope.document).map_err(|error| error.to_string())?;
        let mut ordered: OrderedValue = docx_parse::json::reparse_scanned_model(&serialized, depth)
            .map_err(|error| error.to_string())?;
        resolve_seed_ordered_fonts(&mut ordered, &envelope.document.package.theme);
        let mut values = BTreeMap::new();
        ordered.collect_source_json(&mut values);
        values
    } else {
        BTreeMap::new()
    };
    drop(envelope);
    let package =
        field(Some(&parsed), "package").ok_or_else(|| "parsed DOCX has no package".to_owned())?;
    let document_path = parts.map(|parts| parts.document.as_str()).or(preview_path);
    let mut read = ReadSource::from_package(
        package,
        document_path.unwrap_or(DOCUMENT_PART),
        warnings(&parsed),
    );
    let (mut context, roots) = lower_package(package, source_json, depth);
    context.source.font_alternates = alternates;
    let shape_styles = crate::shape_styles::for_package(package, &context.styles);
    drop(parsed);
    if docx_parse::xml::reads_fields_in_changes() {
        settle_break_changes(&mut context);
    }
    read.provenance = std::mem::take(&mut context.provenance);
    read.provenance.breaks_follow_changes = docx_parse::xml::reads_fields_in_changes();
    read.seeded_comments = seeded_comments(&context.plans);
    if let Some(parts) = parts {
        let comment_raw = comment_raw_sources(&context.styles, &read, depth);
        let represented = represented_controls(&context.plans, &read);
        read.resolve_sources(parts, comment_raw, &represented);
    }
    Ok(LoweredDocx {
        context,
        has_document_path: document_path.is_some(),
        shape_styles,
        referenced_fonts,
        script_fonts: Some(script_fonts),
        roots,
        relationships,
        read,
        preview_shape_sources: None,
    })
}

/// Seeds `envelope` and retains its package context, resolving source provenance against
/// `parts` when the package's parts are at hand.
pub(crate) fn seed_parsed_docx_with(
    document: &EditingDoc,
    envelope: docx_parse::S9WireEnvelope,
    parts: Option<&SourceParts>,
) -> Result<Vec<String>, String> {
    let depth = parts.map(SourceParts::package_depth).unwrap_or_default();
    docx_parse::nesting::with_nesting_stack(depth, || {
        let mut lowered = lower_docx(envelope, parts, depth)?;
        lowered.script_fonts = None;
        seed_lowered(document, lowered, None, SeedMedia::AsParsed, false)
            .map(|fonts| fonts.referenced)
    })
}

/// The fonts a seeded document references, and those of them it names only
/// for East Asian or complex-script text it does not contain.
pub(crate) struct SeededFonts {
    pub(crate) referenced: Vec<String>,
    #[cfg_attr(not(feature = "wasm"), allow(dead_code))]
    pub(crate) unused_script: Vec<String>,
}

/// How seeding writes the images of a package parsed against a media table.
pub(crate) enum SeedMedia<'a> {
    /// As parsed: `media:{n}` tokens, which only a reader holding the
    /// package resolves.
    AsParsed,
    /// As their parts' `data:` URLs, which every replica reads; with
    /// `layout_tokens`, layout still carries the tokens.
    DataUrls {
        table: &'a docx_parse::media::MediaTable,
        layout_tokens: bool,
    },
}

/// Seeds every lowered story into `document` and retains the package context, with the identity
/// index when there is one.
fn seed_lowered(
    document: &EditingDoc,
    lowered: LoweredDocx,
    index: Option<SourceIndex>,
    media: SeedMedia<'_>,
    seed_shape_styles: bool,
) -> Result<SeededFonts, String> {
    let LoweredDocx {
        context,
        shape_styles,
        mut referenced_fonts,
        mut script_fonts,
        mut read,
        preview_shape_sources,
        ..
    } = lowered;
    let scan_sequences = context.opaque_sequences.is_empty() && {
        let txn = document.yrs_doc().transact();
        let stories = txn
            .get_map(crate::STORIES)
            .expect("stories root is declared by EditingDoc::new");
        crate::live_stories(&stories, &txn).next().is_none()
            && txn
                .get_map(crate::identity::SESSION)
                .expect("session root is declared by EditingDoc::new")
                .get(&txn, OPAQUE_SEQUENCES)
                .is_none()
    };
    document
        .create_empty_stories(
            &context
                .plans
                .iter()
                .map(|plan| plan.story_id.clone())
                .collect::<Vec<_>>(),
        )
        .map_err(|error| error.to_string())?;
    let mut batches = Vec::with_capacity(context.plans.len());
    let mut deletes = Vec::with_capacity(context.plans.len());
    let mut shared = SeedAttrs::for_seed();
    for plan in context.plans {
        let (story_id, mut ops, fonts) =
            seed_plan_sharing(plan, script_fonts.as_mut(), &mut shared)?;
        deletes.push((story_id.clone(), vec![ops.remove(0)]));
        batches.push((story_id, ops));
        referenced_fonts.extend(fonts);
    }
    let sources = match media {
        SeedMedia::AsParsed => crate::media::MediaSources::default(),
        SeedMedia::DataUrls {
            table,
            layout_tokens,
        } => crate::media::write_data_urls(
            batches.iter_mut().flat_map(|(_, ops)| ops.iter_mut()),
            table,
            layout_tokens,
        )?,
    };
    let seeded = scan_sequences
        .then(|| {
            seeded_sequence_fields(
                batches.iter().flat_map(|(_, ops)| ops),
                context.package_depth,
            )
        })
        .flatten();
    let ctx = EditCtx::local(String::new(), String::new());
    document
        .apply_raw_story_batches(deletes, &ctx)
        .map_err(|error| error.to_string())?;
    if seed_shape_styles {
        crate::shape_styles::seed(document, shape_styles.as_ref());
    }
    let ranges = document
        .apply_raw_seed_batches(batches, &ctx)
        .map_err(|error| error.to_string())?;
    document.package_depth.set(context.package_depth);
    seed_opaque_sequences(document, &context.opaque_sequences, seeded);
    let spacing = lowered
        .has_document_path
        .then(|| cell_edge_contextual_spacing(&read, &context.styles))
        .flatten();
    seed_cell_edge_spacing(document, spacing);
    document.set_media_sources(sources);
    read.pin(document, &ranges);
    let mut structure = context.source;
    {
        let txn = document.yrs_doc().transact();
        structure.seeded_content = ranges
            .into_iter()
            .filter_map(|(story, range)| {
                let text = crate::story_ref(&txn, &story).ok()?;
                match AsRef::<yrs::branch::Branch>::as_ref(&text).id() {
                    BranchID::Nested(id) if id.client == range.client && id.clock < range.clock => {
                        Some((story, (range.clock, range.len)))
                    }
                    _ => None,
                }
            })
            .collect();
        if let Some(marks) = txn.get_map(crate::RAW_INLINES) {
            structure.raw_marks = marks
                .iter(&txn)
                .filter_map(|(id, value)| match value {
                    Out::Any(value) => Some((id.to_owned(), value)),
                    _ => None,
                })
                .collect();
        }
    }
    read.comment_writes = CommentWrites::watch(document);
    let field_source = (index.as_ref())
        .and_then(|index| index.field_source_of(document, &structure.seeded_content));
    if let Some(index) = index {
        document.retain_source(SourcePackage::Ready(Arc::new(index)));
    }
    document.install_source(
        SourceMetadata {
            styles: context.styles,
            structure,
            read,
            peer_patch_table_styles: OnceLock::new(),
            patch_paragraph_styles: OnceLock::new(),
            builtin_styles: OnceLock::new(),
            preview_shape_sources,
            field_source,
        },
        0,
    );
    if let Some(source) = document.source_metadata()
        && !source.read().ambiguous_safety.is_empty()
    {
        let txn = document.yrs_doc().transact();
        if let Ok(inventory) = crate::content_controls::Inventory::build(document, &txn) {
            let _ = source
                .read()
                .embed_safety
                .set(inventory.occurrence_safety(source.read()));
        }
    }
    Ok(SeededFonts {
        unused_script: script_fonts
            .map(|scan| scan.unused(&referenced_fonts))
            .unwrap_or_default(),
        referenced: referenced_fonts.into_iter().collect(),
    })
}

/// Where the raw XML blocks of every source comment body sit in the comments part, as lowering
/// the body into a story of its own records them.
fn comment_raw_sources(styles: &StyleResolver, read: &ReadSource, depth: usize) -> Vec<RawSource> {
    let mut context = scratch_context(styles.clone(), depth);
    for comment in &read.comments {
        let story = format!("comment:{}", comment.id);
        context
            .locators
            .insert(story.clone(), vec![Step::Comment(comment.id.clone())]);
        visit_story(&mut context, story, &comment.body, scratch_options());
    }
    context.provenance.raw_sources
}

fn scratch_context(styles: StyleResolver, depth: usize) -> LoweringContext {
    LoweringContext {
        package_depth: depth,
        styles,
        theme: None,
        source_json: Arc::new(BTreeMap::new()),
        plans: Vec::new(),
        compatibility_mode: 12,
        root: String::new(),
        paragraphs: Vec::new(),
        opaque_sequences: Vec::new(),
        source: SourceStructure::default(),
        provenance: Provenance::default(),
        locators: HashMap::new(),
    }
}

fn scratch_options() -> StoryOptions {
    StoryOptions {
        include_page_breaks: false,
        append_body_tail: false,
        seed_comments: false,
    }
}

/// How many controls with each captured `w:sdtPr` seeding represents in each source part:
/// control embeds, the controls nested in them and block controls. A header or footer part that
/// several relationships reference counts once; every other story, each note included, counts.
fn represented_controls(plans: &[StoryPlan], read: &ReadSource) -> Represented {
    fn count(raw: Option<&Value>, part: &str, represented: &mut Represented) {
        let key = safety_key(string(raw));
        *represented.entry((part.to_owned(), key)).or_default() += 1;
    }
    fn nested(content: Option<&Value>, part: &str, represented: &mut Represented) {
        for item in array(content) {
            if string(field(Some(item), "kind")) == Some("sdt") {
                let payload = field(Some(item), "payload");
                count(field(payload, "rawPropertiesXml"), part, represented);
                nested(field(payload, "content"), part, represented);
            }
        }
    }
    let mut readers: HashMap<String, &str> = HashMap::new();
    let mut represented = Represented::new();
    for plan in plans {
        let root = story_root(&plan.story_id);
        let Some(part) = read.story_part(root) else {
            continue;
        };
        let alias = read
            .story(root)
            .is_some_and(|story| matches!(story.kind, StoryKind::Header | StoryKind::Footer));
        if alias && *readers.entry(part.clone()).or_insert(root) != root {
            continue;
        }
        for unit in &plan.units {
            let UnitContent::Embed { kind, payload } = &unit.content else {
                continue;
            };
            if matches!(kind.as_str(), "sdt" | "blockSdt") {
                count(payload.get("rawPropertiesXml"), &part, &mut represented);
                nested(payload.get("content"), &part, &mut represented);
            }
        }
    }
    represented
}

fn seeded_comments(plans: &[StoryPlan]) -> HashSet<String> {
    plans
        .iter()
        .flat_map(|plan| plan.comment_coverage.iter().map(|(id, _)| id.clone()))
        .collect()
}

fn warnings(parsed: &Value) -> Vec<String> {
    array(field(Some(parsed), "warnings"))
        .iter()
        .filter_map(|warning| warning.as_str().map(str::to_owned))
        .collect()
}

/// Lowers each `(story, blocks)` into `doc` as its own story with `source`'s styles, for content
/// the session does not hold, such as comment bodies and field results. Returns what lowering
/// left out, pinned to `doc`.
pub(crate) fn seed_blocks(
    doc: &EditingDoc,
    source: Option<&SourceMetadata>,
    stories: &[(String, &[Value])],
) -> Result<Provenance, String> {
    let mut styles = source.map(SourceMetadata::styles).unwrap_or_default();
    seed_styled_blocks(doc, &mut styles, stories)
}

/// [`seed_blocks`] with a style resolver the caller keeps, so many small stories share one copy
/// of the styles and what it already resolved.
pub(crate) fn seed_styled_blocks(
    doc: &EditingDoc,
    styles: &mut StyleResolver,
    stories: &[(String, &[Value])],
) -> Result<Provenance, String> {
    let mut context = scratch_context(std::mem::take(styles), doc.package_depth.get());
    for (story, blocks) in stories {
        visit_story(&mut context, story.clone(), blocks, scratch_options());
    }
    *styles = context.styles;
    doc.create_empty_stories(
        &context
            .plans
            .iter()
            .map(|plan| plan.story_id.clone())
            .collect::<Vec<_>>(),
    )
    .map_err(|error| error.to_string())?;
    let mut provenance = std::mem::take(&mut context.provenance);
    let mut batches = Vec::with_capacity(context.plans.len());
    let mut shared = SeedAttrs::for_seed();
    for plan in context.plans {
        let (story_id, ops, _) = seed_plan_sharing(plan, None, &mut shared)?;
        batches.push((story_id, ops));
    }
    let ranges = doc
        .apply_raw_seed_batches(batches, &EditCtx::local(String::new(), String::new()))
        .map_err(|error| error.to_string())?;
    provenance.pin(doc, &ranges);
    Ok(provenance)
}

/// Source metadata, identity index and referenced fonts for a package whose stories arrive
/// another way, such as shared state, from one lowering.
pub(crate) fn replica_source(
    envelope: docx_parse::S9WireEnvelope,
    parts: Vec<(String, Vec<u8>)>,
    bytes: PackageBytes,
    digest: String,
    depth: usize,
) -> Result<(SourceMetadata, SourceIndex, Vec<String>), String> {
    let ids = PackageIds::scan(&parts);
    let parts = SourceParts::new(parts);
    let LoweredDocx {
        mut context,
        referenced_fonts,
        roots,
        relationships,
        read,
        ..
    } = lower_docx_with(envelope, Some(&parts), None, false, depth)?;
    let index = build_source_index(
        bytes,
        digest,
        &parts,
        ids,
        roots,
        &relationships,
        std::mem::take(&mut context.paragraphs),
        true,
    );
    Ok((
        SourceMetadata {
            styles: context.styles,
            structure: context.source,
            read,
            peer_patch_table_styles: OnceLock::new(),
            patch_paragraph_styles: OnceLock::new(),
            builtin_styles: OnceLock::new(),
            preview_shape_sources: None,
            field_source: None,
        },
        index,
        referenced_fonts.into_iter().collect(),
    ))
}

fn cell_edge_contextual_spacing<'a>(
    read: &ReadSource,
    styles: &'a StyleResolver,
) -> Option<(&'a str, bool)> {
    let flags = read.settings.as_ref()?.get("compatibilityFlags")?;
    if flags.get("compatibilityMode")?.as_f64()? == 12.0
        || !read.document_part.eq_ignore_ascii_case(DOCUMENT_PART)
        || flags.get("allowSpaceOfSameStyleInTable")?.as_bool()?
    {
        return None;
    }
    let relationships = read.relationships.get(&read.document_part)?;
    let names = |part: &str| {
        relationships.values().any(|target| {
            matches!(target, RelationshipTarget::Part(path) if path.eq_ignore_ascii_case(part))
        })
    };
    if !names("word/settings.xml") || !names("word/styles.xml") {
        return None;
    }
    let mut defaults = styles.styles.iter().filter(|(_, style)| {
        style.get("type").and_then(Value::as_str) == Some("paragraph")
            && style.get("default").and_then(Value::as_bool) == Some(true)
    });
    let (id, style) = defaults.next()?;
    if id.is_empty() || defaults.next().is_some() || style.get("name")?.as_str()? != "Normal" {
        return None;
    }
    let normal = styles.resolve_paragraph_style(Some(id));
    let supplies_spacing =
        |style: &Value| boolean(field(style.get("pPr"), "contextualSpacing")) == Some(true);
    let inherited = boolean(field(normal.paragraph.as_ref(), "contextualSpacing")) == Some(true)
        || styles.styles.values().any(|style| {
            string(style.get("type")) == Some("table")
                && (supplies_spacing(style)
                    || array(style.get("tblStylePr")).iter().any(supplies_spacing))
        });
    Some((id, inherited))
}

fn lower_package(
    package: &Value,
    source_json: BTreeMap<String, String>,
    depth: usize,
) -> (LoweringContext, Vec<SourceRoot>) {
    let compatibility_mode = compatibility_mode_from_package(Some(package));
    let mut context = LoweringContext {
        package_depth: depth,
        styles: StyleResolver::new(field(Some(package), "styles")),
        theme: field(Some(package), "theme").cloned(),
        source_json: Arc::new(source_json),
        plans: Vec::new(),
        compatibility_mode,
        root: "body".to_owned(),
        paragraphs: Vec::new(),
        opaque_sequences: Vec::new(),
        source: SourceStructure {
            patch_table_styles_read: true,
            ..SourceStructure::default()
        },
        provenance: Provenance::default(),
        locators: HashMap::from([("body".to_owned(), vec![Step::Body])]),
    };
    let mut roots = vec![("body".to_owned(), SourceStoryKind::Body, None)];
    visit_story(
        &mut context,
        "body".to_owned(),
        array(field(field(Some(package), "document"), "content")),
        StoryOptions {
            include_page_breaks: true,
            append_body_tail: true,
            seed_comments: true,
        },
    );
    for (key, kind) in [
        ("headerEntries", SourceStoryKind::Header),
        ("footerEntries", SourceStoryKind::Footer),
    ] {
        for entry in array(field(Some(package), key)) {
            let Some((relationship_id, part)) = entry_parts(entry) else {
                continue;
            };
            let story_id = format!("hf:{relationship_id}");
            if context.plans.iter().any(|plan| plan.story_id == story_id) {
                continue;
            }
            context.root = story_id.clone();
            context.locators.insert(story_id.clone(), Vec::new());
            roots.push((story_id.clone(), kind, Some(relationship_id.to_owned())));
            visit_story(
                &mut context,
                story_id,
                array(field(Some(part), "content")),
                StoryOptions {
                    include_page_breaks: false,
                    append_body_tail: false,
                    seed_comments: true,
                },
            );
        }
    }
    for (key, prefix, element, kind) in [
        ("footnotes", "fn", "footnote", SourceStoryKind::Footnote),
        ("endnotes", "en", "endnote", SourceStoryKind::Endnote),
    ] {
        for note in array(field(Some(package), key)) {
            let Some(id) = field(Some(note), "id") else {
                continue;
            };
            let story_id = format!("{prefix}:{}", js_string(id));
            context.root = story_id.clone();
            context
                .locators
                .insert(story_id.clone(), vec![Step::Note(element, js_string(id))]);
            roots.push((story_id.clone(), kind, Some(js_string(id))));
            visit_story(
                &mut context,
                story_id,
                array(field(Some(note), "content")),
                StoryOptions {
                    include_page_breaks: false,
                    append_body_tail: false,
                    seed_comments: true,
                },
            );
        }
    }
    (context, roots)
}

const COMMENT_COMPANIONS: [&str; 2] = ["word/commentsExtended.xml", "word/commentsIds.xml"];

/// What the identity index reads from every part of a package, before its parts narrow to the
/// stories: every paragraph ID an XML part uses, and the IDs the comment companion parts
/// reference.
struct PackageIds {
    occupied: BTreeSet<u32>,
    comment_references: BTreeSet<u32>,
}

impl PackageIds {
    fn scan(parts: &[(String, Vec<u8>)]) -> Self {
        Self {
            occupied: docx_parse::paragraph_identity::package_paragraph_ids(parts),
            comment_references: COMMENT_COMPANIONS
                .iter()
                .filter_map(|path| {
                    parts
                        .iter()
                        .find(|(candidate, _)| candidate.eq_ignore_ascii_case(path))
                })
                .flat_map(|(_, xml)| docx_parse::paragraph_identity::paragraph_id_attributes(xml))
                .collect(),
        }
    }
}

/// Indexes the package's paragraph identities: every story part with the
/// root stories seeded from it, and the IDs `ids` read from the whole package.
#[allow(clippy::too_many_arguments)]
fn build_source_index(
    bytes: PackageBytes,
    digest: String,
    parts: &SourceParts,
    ids: PackageIds,
    roots: Vec<SourceRoot>,
    relationships: &[(String, docx_parse::Relationship)],
    paragraphs: Vec<SeededParagraph>,
    local_defaults: bool,
) -> SourceIndex {
    use crate::structured::source::{COMMENTS_PART, ENDNOTES_PART, FOOTNOTES_PART};
    let document_path = &parts.document;
    let find = |path: &str| {
        parts
            .parts
            .iter()
            .find(|(candidate, _)| candidate.eq_ignore_ascii_case(path))
    };
    let mut inputs: Vec<SourcePartInput> = Vec::new();
    let mut add = |path: &str, kind: SourceStoryKind, root: Option<(String, Option<String>)>| {
        let Some((path, xml)) = find(path) else {
            return;
        };
        if let Some(input) = inputs.iter_mut().find(|input| input.path == *path) {
            input.roots.extend(root);
            return;
        }
        let Ok(xml) = std::str::from_utf8(xml) else {
            return;
        };
        inputs.push(SourcePartInput {
            path: path.clone(),
            kind,
            xml: xml.to_owned(),
            roots: root.into_iter().collect(),
        });
    };
    for (story_id, source) in source_story_roots(roots, document_path, relationships) {
        add(
            &source.part_uri,
            source.kind,
            Some((story_id, source.item_id)),
        );
    }
    add(FOOTNOTES_PART, SourceStoryKind::Footnote, None);
    add(ENDNOTES_PART, SourceStoryKind::Endnote, None);
    add(COMMENTS_PART, SourceStoryKind::Comment, None);
    SourceIndex::new(
        digest,
        bytes,
        ids.occupied,
        inputs,
        ids.comment_references,
        paragraphs,
        local_defaults,
    )
}

fn source_story_roots<'a>(
    roots: Vec<SourceRoot>,
    document_path: &'a str,
    relationships: &'a [(String, docx_parse::Relationship)],
) -> impl Iterator<Item = (String, SourceStory)> + 'a {
    use crate::structured::source::{COMMENTS_PART, ENDNOTES_PART, FOOTNOTES_PART};

    roots.into_iter().filter_map(move |(story_id, kind, item)| {
        let part_uri = match kind {
            SourceStoryKind::Body => Some(document_path.to_owned()),
            SourceStoryKind::Footnote => Some(FOOTNOTES_PART.to_owned()),
            SourceStoryKind::Endnote => Some(ENDNOTES_PART.to_owned()),
            SourceStoryKind::Comment => Some(COMMENTS_PART.to_owned()),
            SourceStoryKind::Header | SourceStoryKind::Footer => relationships
                .iter()
                .find(|(id, _)| Some(id) == item.as_ref())
                .and_then(|(_, relationship)| {
                    match docx_parse::resolve_relationship_target(document_path, relationship) {
                        Ok(docx_parse::RelationshipTarget::Internal(path)) => Some(path),
                        _ => None,
                    }
                }),
        }?;
        let item_id =
            item.filter(|_| matches!(kind, SourceStoryKind::Footnote | SourceStoryKind::Endnote));
        Some((
            story_id,
            SourceStory {
                part_uri,
                kind,
                item_id,
            },
        ))
    })
}

/// The identity index of a package, lowered without seeding.
pub(crate) fn source_index(
    bytes: PackageBytes,
    digest: Option<String>,
) -> Result<SourceIndex, String> {
    let digest = digest.unwrap_or_else(|| package_digest(&bytes));
    let (envelope, parts, _, depth) = parse_docx_package_with_depth(
        bytes.clone(),
        digest.clone(),
        &docx_parse::ParseLimits::default(),
    )
    .map_err(|error| error.to_string())?;
    docx_parse::nesting::with_nesting_stack(depth, || {
        let ids = PackageIds::scan(&parts);
        let parts = SourceParts::new(parts);
        let lowered = lower_docx(envelope, None, depth)?;
        Ok(build_source_index(
            bytes,
            digest,
            &parts,
            ids,
            lowered.roots,
            &lowered.relationships,
            lowered.context.paragraphs,
            false,
        ))
    })
}

/// Seeds every story of the parsed package, resolving source provenance against `parts`, and
/// retains its identity index.
/// `digest` is the package's [`package_digest`].
#[allow(clippy::too_many_arguments)]
pub(crate) fn seed_parsed_docx(
    document: &EditingDoc,
    envelope: docx_parse::S9WireEnvelope,
    parts: Vec<(String, Vec<u8>)>,
    bytes: PackageBytes,
    digest: String,
    media: SeedMedia<'_>,
    depth: usize,
    limits: &docx_parse::ParseLimits,
    local_open: bool,
) -> Result<SeededFonts, String> {
    let ids = PackageIds::scan(&parts);
    let parts = SourceParts::new(parts);
    let mut lowered = lower_docx(envelope, Some(&parts), depth)?;
    let mut index = build_source_index(
        bytes,
        digest,
        &parts,
        ids,
        std::mem::take(&mut lowered.roots),
        &lowered.relationships,
        std::mem::take(&mut lowered.context.paragraphs),
        local_open && *limits == docx_parse::ParseLimits::default(),
    );
    index.parse_limits = limits.clone();
    seed_lowered(document, lowered, Some(index), media, true)
}

/// Opens a DOCX: seeds every story and starts a new opening with a fresh
/// generation, so its session anchors are its own; see
/// [`EditingDoc::begin_opening`].
pub fn seed_from_docx(document: &EditingDoc, bytes: &[u8]) -> Result<(), String> {
    let fresh_seed = document.holds_nothing();
    seed_stories(document, bytes)?;
    begin_seeded_opening(document, None, fresh_seed);
    Ok(())
}

/// [`seed_from_docx`] with a fixed opening generation, for a deterministic
/// seed every replica loads as one session.
pub fn seed_from_docx_with_generation(
    document: &EditingDoc,
    bytes: &[u8],
    generation: &str,
) -> Result<(), String> {
    let fresh_seed = document.holds_nothing();
    seed_stories(document, bytes)?;
    begin_seeded_opening(document, Some(generation), fresh_seed);
    Ok(())
}

#[doc(hidden)]
pub fn seed_from_docx_with_generation_and_limits(
    document: &EditingDoc,
    bytes: &[u8],
    generation: &str,
    limits: &docx_parse::ParseLimits,
    local_open: bool,
) -> Result<(), String> {
    let fresh_seed = document.holds_nothing();
    if fresh_seed && document.client_id() != 1 {
        let base = EditingDoc::new(1);
        seed_package(&base, bytes, limits, local_open)?;
        begin_seeded_opening(&base, Some(generation), true);
        let source = base.source.lock().unwrap().take().expect("DOCX source");
        let metadata = base.take_source_metadata().expect("DOCX metadata");
        let mut metadata = Arc::try_unwrap(metadata)
            .map_err(|_| "seeded DOCX metadata is still shared".to_owned())?;
        document
            .apply_verbatim_v1(&base.encode_state_as_update_v1())
            .map_err(|error| error.to_string())?;
        document.ids.adopt(&base.ids);
        metadata.watch_comments(document);
        document.retain_source(source);
        *document.media.lock().unwrap() = base.media.lock().unwrap().take();
        document.set_media_sources(base.media_sources());
        document.package_depth.set(base.package_depth.get());
        document.install_source(metadata, 0);
        document.mark_seeded();
        return Ok(());
    }
    seed_package(document, bytes, limits, local_open)?;
    begin_seeded_opening(document, Some(generation), fresh_seed);
    Ok(())
}

/// Starts the opening and, when the stories were seeded into an empty replica,
/// records them as a fresh seed of the retained package.
fn begin_seeded_opening(document: &EditingDoc, generation: Option<&str>, fresh_seed: bool) {
    document.begin_opening(generation);
    if fresh_seed {
        document.mark_seeded();
    }
}

/// [`seed_from_docx`] from a parsed package of `bytes` with its images inline, and the parts `bytes` inflate to.
// Used by betteroffice-docx; not part of the stable API.
#[doc(hidden)]
pub fn seed_from_parsed_docx(
    document: &EditingDoc,
    envelope: docx_parse::S9WireEnvelope,
    parts: Vec<(String, Vec<u8>)>,
    bytes: &[u8],
    depth: usize,
) -> Result<(), String> {
    seed_parsed_docx(
        document,
        envelope,
        parts,
        PackageBytes::from(bytes),
        package_digest(bytes),
        SeedMedia::AsParsed,
        depth,
        &docx_parse::ParseLimits::default(),
        false,
    )?;
    document.begin_opening(None);
    Ok(())
}

/// Seeds every story of a DOCX without starting an opening.
/// Seeds `bytes` with only the body's first `blocks` blocks, parsed and
/// lowered, and the other stories they or the pages need, to paint the first
/// pages before the document is seeded in full. The result is for display
/// only. Its cut is not a real end of the document, so it is laid out with a
/// prefix pass that stops short of it
/// (`layout_document_with_regions_prefix_retained_json`); a pass that reaches
/// it needs more blocks. Seeds nothing and returns `false` for a document no
/// cut of which lays out like the whole (see
/// [`docx_parse::parse_docx_s9_preview_from_parts`]), which opens in full.
pub fn seed_docx_preview(
    document: &EditingDoc,
    bytes: &[u8],
    blocks: usize,
) -> Result<bool, String> {
    let Some((envelope, media, _, document_path, connectors, depth)) =
        parse_docx_preview(bytes.into(), blocks, None).map_err(|error| error.to_string())?
    else {
        return Ok(false);
    };
    docx_parse::nesting::with_nesting_stack(depth, || {
        seed_preview_envelope(document, envelope, media, &document_path, connectors, depth)
            .map(|_| true)
    })
}

/// The parse [`seed_docx_preview`] seeds from and the media its images name,
/// or `None` when it refuses one.
pub(crate) fn parse_docx_preview(
    bytes: PackageBytes,
    blocks: usize,
    paragraph_budget: Option<usize>,
) -> Result<
    Option<(
        docx_parse::S9WireEnvelope,
        docx_parse::media::MediaTable,
        bool,
        String,
        docx_parse::s9::PreviewConnectorSources,
        usize,
    )>,
    docx_parse::ParseError,
> {
    let (parts, media) = docx_parse::media_table_parts_bytes(&bytes)?;
    let limits = docx_parse::ParseLimits::default();
    let (envelope, depth) = docx_parse::s9::parse_docx_preview_with_connectors_and_depth(
        &parts,
        &media,
        blocks,
        docx_parse::S9ParseOptions {
            source_ordinals: true,
            determinism_seed: Some(PREVIEW_SEED.to_owned()),
            ..docx_parse::S9ParseOptions::default()
        },
        &limits,
        paragraph_budget,
    )?;
    let Some((envelope, budget_stopped, connectors)) = envelope else {
        return Ok(None);
    };
    let document_path = docx_parse::relationships::office_document_path(
        &parts,
        &mut docx_parse::xml::ParseBudget::new(&limits),
    )?;
    Ok(Some((
        envelope,
        media,
        budget_stopped,
        document_path,
        connectors,
        depth,
    )))
}

/// Seeds a preview parse and keeps the media its images name; returns the
/// fonts it references, and those of them it names only for East Asian or
/// complex-script text its cut does not contain.
pub(crate) fn seed_preview_envelope(
    document: &EditingDoc,
    envelope: docx_parse::S9WireEnvelope,
    media: docx_parse::media::MediaTable,
    document_path: &str,
    connectors: docx_parse::s9::PreviewConnectorSources,
    depth: usize,
) -> Result<SeededFonts, String> {
    let mut lowered = lower_docx_with(envelope, None, Some(document_path), true, depth)?;
    retain_referenced_body_stories(&mut lowered.context.plans);
    if !connectors.is_empty() {
        let roots = source_story_roots(
            std::mem::take(&mut lowered.roots),
            document_path,
            &lowered.relationships,
        );
        lowered.preview_shape_sources = Some(
            crate::bridge::group_pictures::preview_connector_sources(connectors, roots),
        );
    }
    let fonts = seed_lowered(document, lowered, None, SeedMedia::AsParsed, true)?;
    document.install_media(media);
    Ok(fonts)
}

/// The seed for IDs a preview's parse generates. A preview is never saved,
/// so it does not hash the package for the IDs a full open would generate.
const PREVIEW_SEED: &str = "0000000000000000000000000000000000000000000000000000000000000001";

/// Drops the body's nested stories, such as table cells, that the (cut) body
/// no longer reaches. Headers, footers, notes and comments stay whole.
fn retain_referenced_body_stories(plans: &mut Vec<StoryPlan>) {
    fn reach<'a>(value: &'a Value, found: &mut Vec<&'a str>) {
        match value {
            Value::String(text) => found.push(text),
            Value::Array(values) => values.iter().for_each(|value| reach(value, found)),
            Value::Object(fields) => fields.values().for_each(|value| reach(value, found)),
            _ => {}
        }
    }
    let nested = |id: &str| id.starts_with("body:");
    let index: HashMap<String, usize> = plans
        .iter()
        .enumerate()
        .map(|(position, plan)| (plan.story_id.clone(), position))
        .collect();
    let mut keep: HashSet<usize> = plans
        .iter()
        .enumerate()
        .filter(|(_, plan)| !nested(&plan.story_id))
        .map(|(position, _)| position)
        .collect();
    let mut queue: Vec<usize> = keep.iter().copied().collect();
    while let Some(position) = queue.pop() {
        let mut found = Vec::new();
        for unit in &plans[position].units {
            if let UnitContent::Embed { payload, .. } = &unit.content {
                payload.values().for_each(|value| reach(value, &mut found));
            }
        }
        for id in found {
            if let Some(&child) = index.get(id)
                && keep.insert(child)
            {
                queue.push(child);
            }
        }
    }
    let mut position = 0;
    plans.retain(|_| {
        position += 1;
        keep.contains(&(position - 1))
    });
}

/// Seeds `bytes` as the browser editor opens them: `data:` URLs in the
/// stories, tokens in layout.
#[cfg(test)]
pub(crate) fn seed_with_layout_tokens(document: &EditingDoc, bytes: &[u8]) -> Result<(), String> {
    let fresh_seed = document.holds_nothing();
    let source = PackageBytes::from(bytes);
    let digest = package_digest(&source);
    let (envelope, parts, media, depth) =
        parse_docx_package_with_media(source.clone(), digest.clone())?;
    seed_parsed_docx(
        document,
        envelope,
        parts,
        source,
        digest,
        SeedMedia::DataUrls {
            table: &media,
            layout_tokens: true,
        },
        depth,
        &docx_parse::ParseLimits::default(),
        true,
    )?;
    document.install_media(media);
    begin_seeded_opening(document, None, fresh_seed);
    Ok(())
}

pub(crate) fn seed_stories(document: &EditingDoc, bytes: &[u8]) -> Result<(), String> {
    seed_package(document, bytes, &docx_parse::ParseLimits::default(), true)
}

pub(crate) fn seed_stories_with_limits(
    document: &EditingDoc,
    bytes: &[u8],
    limits: &docx_parse::ParseLimits,
) -> Result<(), String> {
    seed_package(document, bytes, limits, false)
}

fn seed_package(
    document: &EditingDoc,
    bytes: &[u8],
    limits: &docx_parse::ParseLimits,
    local_open: bool,
) -> Result<(), String> {
    let digest = package_digest(bytes);
    let bytes = PackageBytes::from(bytes);
    let (envelope, parts, media, depth) =
        parse_docx_package_with_depth(bytes.clone(), digest.clone(), limits)
            .map_err(|error| error.to_string())?;
    docx_parse::nesting::with_nesting_stack(depth, || {
        seed_parsed_docx(
            document,
            envelope,
            parts,
            bytes,
            digest,
            SeedMedia::DataUrls {
                table: &media,
                layout_tokens: false,
            },
            depth,
            limits,
            local_open,
        )?;
        document.install_media(media);
        Ok(())
    })
}

#[cfg(test)]
#[allow(dead_code)]
#[path = "../tests/support/structured_fixture.rs"]
pub(crate) mod fixture;

#[cfg(test)]
#[path = "../tests/support/header_footer_alias_fixture.rs"]
pub(crate) mod header_footer_alias_fixture;

#[cfg(test)]
mod header_footer_alias_tests {
    use super::*;

    fn main_seed(doc: &EditingDoc, bytes: &[u8]) -> Vec<String> {
        let envelope = parse_docx_for_edit(bytes).unwrap();
        let mut lowered = lower_docx(envelope, None, 0).unwrap();
        let stories = lowered
            .context
            .plans
            .iter()
            .map(|plan| plan.story_id.clone())
            .collect::<Vec<_>>();
        doc.create_empty_stories(&stories).unwrap();
        let mut deletes = Vec::new();
        let mut batches = Vec::new();
        for plan in lowered.context.plans {
            let (story, mut ops, _) = seed_plan(plan, lowered.script_fonts.as_mut()).unwrap();
            deletes.push((story.clone(), vec![ops.remove(0)]));
            batches.push((story, ops));
        }
        let ctx = EditCtx::local("", "");
        doc.apply_raw_story_batches(deletes, &ctx).unwrap();
        doc.apply_raw_seed_batches(batches, &ctx).unwrap();
        seed_opaque_sequences(doc, &lowered.context.opaque_sequences, None);
        doc.begin_opening(Some("singleton"));
        stories
    }

    #[test]
    fn packages_match_main_state_story_order_and_paragraph_allocation() {
        for (headers, footers) in [
            (vec![("rId7", "header1.xml")], vec![]),
            (
                vec![("rId7", "header1.xml"), ("rId9", "./header1.xml")],
                vec![("rId11", "footer1.xml"), ("rId13", "./footer1.xml")],
            ),
            (
                vec![("rId9", "header2.xml"), ("rId7", "header1.xml")],
                vec![("rId11", "footer1.xml")],
            ),
        ] {
            let bytes = header_footer_alias_fixture::package(&headers, &footers);
            let doc = EditingDoc::new(41);
            seed_from_docx_with_generation(&doc, &bytes, "singleton").unwrap();
            let baseline = EditingDoc::new(41);
            let order = main_seed(&baseline, &bytes);
            let expected_order: Vec<_> = std::iter::once("body".to_owned())
                .chain(
                    headers
                        .iter()
                        .chain(&footers)
                        .map(|(id, _)| format!("hf:{id}")),
                )
                .collect();
            assert_eq!(order, expected_order);
            assert_eq!(
                doc.encode_state_as_update_v1(),
                baseline.encode_state_as_update_v1()
            );
            assert!(doc.header_footer_aliases().is_empty());
            let txn = doc.yrs_doc().transact();
            assert!(
                !txn.get_map(crate::identity::SESSION)
                    .unwrap()
                    .contains_key(&txn, "hfAliases")
            );
            let stories: BTreeSet<_> = txn
                .get_map(crate::STORIES)
                .unwrap()
                .keys(&txn)
                .map(str::to_owned)
                .collect();
            let expected: BTreeSet<_> = std::iter::once("body".to_owned())
                .chain(
                    headers
                        .iter()
                        .chain(&footers)
                        .map(|(id, _)| crate::header_footer::story_id(id)),
                )
                .collect();
            assert_eq!(stories, expected);
            drop(txn);
            for story in stories {
                let ids = |document: &EditingDoc| {
                    document
                        .paragraphs(&story)
                        .unwrap()
                        .into_iter()
                        .map(|paragraph| paragraph.para_id)
                        .collect::<Vec<_>>()
                };
                assert_eq!(ids(&doc), ids(&baseline));
            }
            assert_eq!(
                doc.create_story("next", "", "Normal", "left").unwrap(),
                baseline.create_story("next", "", "Normal", "left").unwrap()
            );
        }
    }
}

#[cfg(test)]
mod tests {
    #[test]
    fn condensed_fonts_use_table_hints_without_rewriting_the_requested_face() {
        const SWISS: &str = "020F0506020204030204";
        const LIGHT: &str = "020B0306020204030204";
        const ROMAN: &str = "02020506020204030204";
        const VERY_CONDENSED: &str = "020F0508020204030204";
        const REGULAR: &str = "020F0503020204030204";
        let latin = ("variable", "00");
        let calibri: &[&str] = &["Calibri"];
        let cambria: &[&str] = &["Cambria"];
        let none: &[&str] = &[];
        for (face, alternate, family, panose, (pitch, charset), expected) in [
            ("Garden", "", "swiss", SWISS, latin, calibri),
            ("Orchard", "", "roman", ROMAN, latin, cambria),
            (
                "Garden",
                "Arial",
                "swiss",
                "020f0506020204030204",
                latin,
                &["Arial", "Calibri"],
            ),
            (
                "Garden",
                "Willow, Orch Sans ,,garden,WILLOW",
                "",
                "",
                latin,
                &["Willow", "Orch Sans"],
            ),
            ("Garden", "calibri", "swiss", SWISS, latin, &["calibri"]),
            ("Aptos Narrow", "Arial", "swiss", SWISS, latin, none),
            ("Open Sans Light", "", "swiss", LIGHT, latin, none),
            ("Open Sans ExtraBold", "", "swiss", SWISS, latin, none),
            ("Impact", "", "swiss", SWISS, latin, none),
            ("Garden Light", "", "swiss", SWISS, latin, calibri),
            ("Lucida Grande", "Segoe UI", "swiss", REGULAR, latin, none),
            ("Verdana,Bold", "Arial", "swiss", REGULAR, latin, none),
            ("Garden,Bold", "Arial", "swiss", REGULAR, latin, none),
            ("Garden", "", "roman", SWISS, latin, cambria),
            ("Garden", "", "swiss", ROMAN, latin, calibri),
            ("Garden", "", "swiss", VERY_CONDENSED, latin, calibri),
            ("Narrow street", "", "swiss", REGULAR, latin, none),
            ("Garden", "", "swiss", "020F0506", latin, none),
            ("Garden", "", "swiss", "020F05060202040302zz", latin, none),
            ("Garden", "", "swiss", SWISS, ("fixed", "00"), none),
            ("Garden", "", "swiss", SWISS, ("variable", "02"), none),
            ("Garden", "", "decorative", SWISS, latin, none),
            ("Garden", "", "swiss", "050F0506020204030204", latin, none),
            ("Garden", "Willow|0|1", "swiss", SWISS, latin, calibri),
        ] {
            let body = format!(
                r#"<w:p><w:r><w:rPr><w:rFonts w:ascii="{face}" w:hAnsi="{face}"/></w:rPr><w:t>Silver lanterns</w:t></w:r></w:p>"#
            );
            let fonts = format!(
                r#"<w:fonts {}><w:font w:name="{face}"><w:altName w:val="{alternate}"/><w:panose1 w:val="{panose}"/><w:charset w:val="{charset}"/><w:family w:val="{family}"/><w:pitch w:val="{pitch}"/></w:font></w:fonts>"#,
                fixture::NS
            );
            let bytes = fixture::Package::new(&body)
                .part(
                    "fontTable.xml",
                    "rIdFonts",
                    "fontTable",
                    "fontTable",
                    &fonts,
                )
                .bytes();
            let doc = EditingDoc::new(1);
            seed_stories(&doc, &bytes).unwrap();
            let source = doc.source_metadata().unwrap();
            assert_eq!(
                source
                    .font_alternates()
                    .get(&face.to_lowercase())
                    .map_or(&[][..], Vec::as_slice),
                expected,
                "{face} {family} {panose} {pitch} {charset}"
            );
            assert_eq!(doc.save_docx().unwrap().bytes, bytes);
        }
    }

    #[test]
    fn preview_checks_the_main_part_before_seeding_cell_spacing() {
        let styles = format!(
            r#"<w:styles {}><w:style w:type="paragraph" w:default="1" w:styleId="N"><w:name w:val="Normal"/></w:style></w:styles>"#,
            fixture::NS
        );
        let settings = format!(
            r#"<w:settings {}><w:compat><w:compatSetting w:name="compatibilityMode" w:uri="http://schemas.microsoft.com/office/word" w:val="15"/></w:compat></w:settings>"#,
            fixture::NS
        );
        let mut parts = fixture::Package::new(&"<w:p/>".repeat(5))
            .part("styles.xml", "", "", "styles", &styles)
            .part("settings.xml", "", "", "settings", &settings)
            .rel("rIdStyles", "styles", "/word/styles.xml")
            .rel("rIdSettings", "settings", "/word/settings.xml")
            .parts();
        let preview_style = |parts: &[(String, Vec<u8>)]| {
            let bytes = ooxml_opc::rezip_parts(parts).unwrap();
            let doc = EditingDoc::new(7);
            assert!(seed_docx_preview(&doc, &bytes, 2).unwrap());
            let txn = doc.yrs_doc().transact();
            txn.get_map(crate::identity::SESSION)
                .unwrap()
                .get(&txn, CELL_EDGE_CONTEXTUAL_SPACING)
        };
        assert_eq!(
            preview_style(&parts),
            Some(Out::Any(
                Any::from_json(r#"{"styleId":"N","inherited":false}"#).unwrap()
            ))
        );
        for (name, bytes) in &mut parts {
            match name.as_str() {
                "word/document.xml" => *name = "word2/document.xml".to_owned(),
                "word/_rels/document.xml.rels" => {
                    *name = "word2/_rels/document.xml.rels".to_owned()
                }
                "[Content_Types].xml" | "_rels/.rels" => {
                    *bytes = std::str::from_utf8(bytes)
                        .unwrap()
                        .replace("word/document.xml", "word2/document.xml")
                        .into_bytes();
                }
                _ => {}
            }
        }
        assert_eq!(preview_style(&parts), None);
    }

    fn assert_pins_match_story(doc: &EditingDoc, provenance: &Provenance) {
        let txn = doc.yrs_doc().transact();
        let pins = provenance
            .inline
            .iter()
            .map(|record| &record.pin)
            .chain(provenance.relocated.iter().map(|record| &record.pin));
        for pin in pins {
            assert_eq!(
                pin.position,
                Pin::sticky(&txn, &pin.story, pin.unit),
                "{}:{}",
                pin.story,
                pin.unit
            );
        }
    }

    #[test]
    fn restyle_provenance_requires_locally_recorded_seed_ids() {
        let bytes = fixture::Package::new(&fixture::para("00000001", &fixture::run("aa"))).bytes();
        let doc = EditingDoc::new(7);
        seed_from_docx(&doc, &bytes).unwrap();
        let source = doc.source_metadata().unwrap();
        let txn = doc.yrs_doc().transact();
        let story = crate::story_ref(&txn, "body").unwrap();
        assert!(source.paragraph_content_unchanged(&txn, &story, "body", 0, 2));
        let shared: SourceMetadata =
            serde_json::from_value(serde_json::to_value(source.as_ref()).unwrap()).unwrap();
        assert!(!shared.paragraph_content_unchanged(&txn, &story, "body", 0, 2));
    }

    #[test]
    fn a_merged_cell_keeps_note_of_the_line_its_last_row_draws() {
        let line = |side: &str, style: &str| {
            format!("<w:{side} w:val=\"{style}\" w:sz=\"8\" w:color=\"FF0000\"/>")
        };
        let outer = format!(
            "<w:tblBorders>{}{}</w:tblBorders>",
            line("bottom", "single"),
            line("insideH", "nil")
        );
        let own = |style: &str| format!("<w:tcBorders>{}</w:tcBorders>", line("bottom", style));
        for (table, first, last, expected) in [
            (outer.as_str(), String::new(), String::new(), Some("single")),
            (outer.as_str(), String::new(), own("nil"), Some("nil")),
            (outer.as_str(), own("double"), String::new(), None),
            ("", String::new(), own("double"), Some("double")),
            ("", String::new(), String::new(), None),
            ("", own("nil"), own("double"), Some("double")),
        ] {
            let body = format!(
                concat!(
                    "<w:tbl><w:tblPr>{}</w:tblPr><w:tblGrid><w:gridCol w:w=\"900\"/>",
                    "<w:gridCol w:w=\"900\"/></w:tblGrid>",
                    "<w:tr><w:tc><w:tcPr><w:vMerge w:val=\"restart\"/>{}</w:tcPr><w:p/></w:tc>",
                    "<w:tc><w:p/></w:tc></w:tr><w:tr><w:tc><w:tcPr><w:vMerge/>{}</w:tcPr><w:p/></w:tc>",
                    "<w:tc><w:p/></w:tc></w:tr></w:tbl>"
                ),
                table, first, last
            );
            let doc = EditingDoc::new(74110);
            seed_from_docx(&doc, &fixture::Package::new(&body).bytes()).unwrap();
            let source = doc.source_metadata().unwrap();
            let kept = source.structure.merged_lines.get("body:t0:r0c0");
            let style = kept.and_then(|kept| match &kept.last {
                Any::Map(side) => side.get("style").map(|style| style.to_string()),
                _ => None,
            });
            assert_eq!(style.as_deref(), expected, "{table} {first} {last}");
            let bottom = || {
                let env = crate::bridge::RenderEnv::default();
                let blocks = crate::bridge::yrs_doc_to_layout_blocks(&doc, "body", &env).unwrap();
                let docx_layout::types::LayoutBlock::Table(table) = &blocks[0] else {
                    panic!()
                };
                let borders = table.rows[0].cells[0].borders.clone();
                borders.and_then(|borders| borders.bottom?.style)
            };
            if let Some(line) = expected.filter(|line| *line != "nil") {
                let line = Some(if line == "single" { "solid" } else { line });
                assert_eq!(bottom().as_deref(), line, "{table} {first} {last}");
                let (editor, cell) = (EditCtx::local("", ""), crate::CellLoc::new("body", 0, 1, 1));
                let crossed = crate::TableRange::cell(crate::CellLoc::new("body", 0, 0, 0));
                let diagonal = Any::from_json(r#"{"style":"single","size":8}"#).unwrap();
                doc.set_cell_borders(
                    &editor,
                    &crossed,
                    &HashMap::from([("tl2br".to_owned(), diagonal)]),
                )
                .unwrap();
                assert_eq!(bottom().as_deref(), line, "{table} {first} {last}");
                doc.insert_row(&editor, &cell, true).unwrap();
                assert_ne!(bottom().as_deref(), line, "{table} {first} {last}");
            }
        }
    }

    #[test]
    fn seed_ranges_pin_every_story_unit_like_sticky_index() {
        let mut parts = fixture::principal_parts();
        for (path, bytes) in &mut parts {
            let paragraph = match path.as_str() {
                "word/document.xml" => Some(("10000006", "Inner")),
                "word/footnotes.xml" => Some(("20000004", "Footnote text")),
                "word/comments.xml" => Some(("30000001", "Please review")),
                _ => None,
            };
            if let Some((id, text)) = paragraph {
                let mut original = fixture::para(id, &fixture::run(text));
                if path.as_str() == "word/document.xml" {
                    original = original.replace(" xml:space=\"preserve\"", "");
                }
                let content = format!(
                    r#"{}<x:mark xmlns:x="urn:example:unmodeled"/><m:oMath><m:r><m:t>x=1</m:t></m:r></m:oMath><w:r><w:br w:type="page"/><w:br w:type="column"/></w:r>{}"#,
                    fixture::run("a😀b"),
                    fixture::run(text)
                );
                let xml = std::str::from_utf8(bytes).unwrap();
                assert!(xml.contains(&original));
                *bytes = xml
                    .replace(&original, &fixture::para(id, &content))
                    .into_bytes();
            }
        }
        let bytes = ooxml_opc::rezip_parts(&parts).unwrap();
        let LoweredDocx {
            context, mut read, ..
        } = lower_docx(parse_docx_for_edit(&bytes).unwrap(), None, 0).unwrap();
        let doc = EditingDoc::new(74102);
        let stories: Vec<String> = context
            .plans
            .iter()
            .map(|plan| plan.story_id.clone())
            .collect();
        doc.create_empty_stories(&stories).unwrap();
        let batches = context
            .plans
            .into_iter()
            .map(|plan| {
                let (story, ops, _) = seed_plan(plan, None).unwrap();
                (story, ops)
            })
            .collect();
        let ranges = doc
            .apply_raw_seed_batches(batches, &EditCtx::local("", ""))
            .unwrap();
        assert_eq!(ranges.len(), stories.len());
        assert!(ranges.contains_key("fn:1"));
        assert!(read.provenance.tables.len() >= 2);
        assert!(!read.provenance.relocated.is_empty());
        assert!(
            read.provenance
                .inline
                .iter()
                .any(|record| matches!(record.content, InlineSource::Omitted { .. }))
        );
        assert!(
            read.provenance
                .inline
                .iter()
                .any(|record| matches!(record.content, InlineSource::Break { .. }))
        );
        for (story, range) in &ranges {
            for unit in 0..=range.len + 1 {
                read.provenance.relocated.push(Relocated {
                    pin: Pin::new(story, unit),
                    para_id: String::new(),
                });
            }
        }
        read.provenance.relocated.push(Relocated {
            pin: Pin::new("missing", 0),
            para_id: String::new(),
        });
        read.pin(&doc, &ranges);
        assert_pins_match_story(&doc, &read.provenance);
        let comments: Vec<_> = read
            .comments
            .iter()
            .map(|comment| (format!("comment:{}", comment.id), comment.body.as_slice()))
            .collect();
        let provenance = seed_blocks(&doc, None, &comments).unwrap();
        assert!(!provenance.inline.is_empty());
        assert_pins_match_story(&doc, &provenance);

        let seeded = EditingDoc::new(74103);
        crate::seed_from_docx(&seeded, &bytes).unwrap();
        let source = seeded.source_metadata().unwrap();
        assert_pins_match_story(&seeded, &source.read().provenance);
    }

    #[test]
    fn stories_outside_the_seed_contract_pin_with_the_slow_path() {
        let doc = EditingDoc::new(74104);
        doc.create_story("nonempty", "a😀b", "Normal", "left")
            .unwrap();
        doc.create_empty_stories(&["nonmonotonic".into(), "formatted".into(), "deleted".into()])
            .unwrap();
        let insert = |index, text: &str| RawOp::Insert {
            index,
            text: text.to_owned(),
            attrs: Attrs::new(),
        };
        let batches = vec![
            ("nonempty".into(), vec![insert(0, "x")]),
            (
                "nonmonotonic".into(),
                vec![
                    RawOp::Delete { index: 0, len: 1 },
                    insert(0, "a😀b"),
                    insert(0, "x"),
                ],
            ),
            (
                "formatted".into(),
                vec![
                    RawOp::Delete { index: 0, len: 1 },
                    insert(0, "a😀b"),
                    RawOp::Format {
                        index: 0,
                        len: 1,
                        attrs: Attrs::from([(Arc::from("bold"), Any::Bool(true))]),
                    },
                    insert(4, "x"),
                ],
            ),
            (
                "deleted".into(),
                vec![
                    RawOp::Delete { index: 0, len: 1 },
                    insert(0, "a😀b"),
                    RawOp::Delete { index: 0, len: 1 },
                ],
            ),
        ];
        let ranges = doc
            .apply_raw_seed_batches(batches, &EditCtx::local("", ""))
            .unwrap();
        assert!(ranges.is_empty());
        let mut provenance = Provenance::default();
        {
            let txn = doc.yrs_doc().transact();
            for story in [
                "nonempty",
                "nonmonotonic",
                "formatted",
                "deleted",
                "missing",
            ] {
                let len = crate::story_ref(&txn, story).map_or(0, |text| text.len(&txn));
                for unit in 0..=len + 1 {
                    provenance.relocated.push(Relocated {
                        pin: Pin::new(story, unit),
                        para_id: String::new(),
                    });
                }
            }
        }
        provenance.pin(&doc, &ranges);
        assert_pins_match_story(&doc, &provenance);
    }

    #[test]
    fn placeholder_delete_commit_preserves_single_transaction_seed_bytes() {
        let bytes = include_bytes!("../../../apps/demo/public/betteroffice-demo.docx");
        let mut lowered = lower_docx(parse_docx_for_edit(bytes).unwrap(), None, 0).unwrap();
        let original = EditingDoc::new(1);
        original
            .create_empty_stories(
                &lowered
                    .context
                    .plans
                    .iter()
                    .map(|plan| plan.story_id.clone())
                    .collect::<Vec<_>>(),
            )
            .unwrap();
        let batches = lowered
            .context
            .plans
            .into_iter()
            .map(|plan| {
                let (story_id, ops, _) = seed_plan(plan, lowered.script_fonts.as_mut()).unwrap();
                (story_id, ops)
            })
            .collect();
        original
            .apply_raw_story_batches(batches, &EditCtx::local(String::new(), String::new()))
            .unwrap();
        seed_opaque_sequences(&original, &lowered.context.opaque_sequences, None);

        let split = EditingDoc::new(1);
        let lowered = lower_docx(parse_docx_for_edit(bytes).unwrap(), None, 0).unwrap();
        seed_lowered(&split, lowered, None, SeedMedia::AsParsed, false).unwrap();
        assert_eq!(
            split.encode_state_as_update_v1(),
            original.encode_state_as_update_v1()
        );
    }

    fn cell_spacing_entry(doc: &yrs::Doc) -> Option<Out> {
        let txn = doc.transact();
        txn.get_map(crate::identity::SESSION)
            .unwrap()
            .get(&txn, CELL_EDGE_CONTEXTUAL_SPACING)
    }

    #[test]
    fn different_cell_spacing_markers_converge() {
        for spacing in [("N", true), ("Other", false)] {
            let left = EditingDoc::new(2);
            let right = EditingDoc::new(3);
            seed_cell_edge_spacing(&left, Some(("N", false)));
            seed_cell_edge_spacing(&right, Some(spacing));
            let a = cell_spacing_entry(left.yrs_doc());
            let b = cell_spacing_entry(right.yrs_doc());
            assert_ne!(a, b);
            let state = left.encode_state_as_update_v1();
            left.apply_update_v1(&right.encode_state_as_update_v1())
                .unwrap();
            right.apply_update_v1(&state).unwrap();
            let merged = cell_spacing_entry(left.yrs_doc());
            assert!(merged == a || merged == b);
            assert_eq!(merged, cell_spacing_entry(right.yrs_doc()));
        }
    }

    #[test]
    fn a_removed_cell_spacing_decision_can_be_seeded_again() {
        let spacings = [("N", false), ("N", true), ("Other", false), ("Other", true)];
        for first in spacings {
            for second in spacings {
                let doc = EditingDoc::new(2);
                seed_cell_edge_spacing(&doc, Some(first));
                seed_cell_edge_spacing(&doc, None);
                assert_eq!(cell_spacing_entry(doc.yrs_doc()), None);
                seed_cell_edge_spacing(&doc, Some(second));
                let fresh = EditingDoc::new(3);
                seed_cell_edge_spacing(&fresh, Some(second));
                assert_eq!(
                    cell_spacing_entry(doc.yrs_doc()),
                    cell_spacing_entry(fresh.yrs_doc())
                );
            }
        }
    }

    #[test]
    fn cell_spacing_is_one_independent_marker_across_seed_and_sync() {
        use yrs::updates::decoder::Decode;
        use yrs::{StateVector, Update};

        let package = |flag: &str| {
            let styles = format!(
                r#"<w:styles {}><w:style w:type="paragraph" w:default="1" w:styleId="N"><w:name w:val="Normal"/></w:style></w:styles>"#,
                fixture::NS
            );
            let settings = format!(
                r#"<w:settings {}><w:compat>{flag}<w:compatSetting w:name="compatibilityMode" w:uri="http://schemas.microsoft.com/office/word" w:val="15"/></w:compat></w:settings>"#,
                fixture::NS
            );
            fixture::Package::new(&fixture::para("00000001", &fixture::run("X")))
                .styles(&styles)
                .part("settings.xml", "rIdSet", "settings", "settings", &settings)
                .bytes()
        };
        let seed = |client, bytes: &[u8]| {
            let doc = EditingDoc::new(client);
            seed_from_docx_with_generation_and_limits(
                &doc,
                bytes,
                "fixed",
                &docx_parse::ParseLimits::default(),
                true,
            )
            .unwrap();
            doc
        };
        let bytes = package("");
        let left = seed(2, &bytes);
        let right = seed(3, &bytes);
        let state = left.encode_state_as_update_v1();
        assert_eq!(right.encode_state_as_update_v1(), state);
        left.apply_update_v1(&right.encode_state_as_update_v1())
            .unwrap();
        right.apply_update_v1(&state).unwrap();
        assert_eq!(left.encode_state_as_update_v1(), state);
        assert_eq!(right.encode_state_as_update_v1(), state);

        let marker = EditingDoc::new(4);
        seed_cell_edge_spacing(&marker, Some(("N", false)));
        let clocks = marker.yrs_doc().transact().state_vector();
        let client = cell_spacing_client("N", false);
        assert!(client > 1 << 32 && client < crate::SEED_CLIENT_START);
        assert_ne!(client, SEQUENCE_METADATA_CLIENT);
        assert_eq!(clocks.get(&yrs::ClientID::new(client)), 1);
        for i in 0..64 {
            let style_id = format!("Style{i}Normal");
            for inherited in [false, true] {
                let client = cell_spacing_client(&style_id, inherited);
                assert!((1 << 51..1 << 52).contains(&client));
                assert!(client < crate::SEED_CLIENT_START);
                let doc = EditingDoc::new(4);
                seed_cell_edge_spacing(&doc, Some((&style_id, inherited)));
                let state = doc.encode_state_as_update_v1();
                crate::update_chunks::validate_peer_update(&state, &BTreeMap::new(), 5, 0).unwrap();
            }
        }

        let without = seed(5, &package("<w:allowSpaceOfSameStyleInTable/>"));
        assert_eq!(
            crate::deterministic::encode_state_as_update_v1(&left.yrs_doc().transact(), &clocks),
            without.encode_state_as_update_v1()
        );

        let plain = yrs::Doc::with_client_id(6);
        plain.get_or_insert_map(crate::STORIES);
        plain.get_or_insert_map(crate::identity::SESSION);
        let original = cell_spacing_entry(left.yrs_doc());
        assert!(original.is_some());
        assert_eq!(cell_spacing_entry(without.yrs_doc()), None);
        plain
            .transact_mut()
            .apply_update(Update::decode_v1(&state).unwrap())
            .unwrap();
        let update = {
            let mut txn = plain.transact_mut();
            let body = crate::story_ref(&txn, "body").unwrap();
            yrs::Text::insert(&body, &mut txn, 0, "new ");
            txn.encode_update_v1()
        };
        left.apply_update_v1(&update).unwrap();
        let synced = left.encode_state_as_update_v1();
        assert_ne!(synced, state);
        assert_eq!(cell_spacing_entry(&plain), original);
        assert_eq!(cell_spacing_entry(left.yrs_doc()), original);
        assert_eq!(
            crate::deterministic::encode_state_as_update_v1(
                &plain.transact(),
                &StateVector::default()
            ),
            synced
        );
    }

    #[test]
    fn opaque_sequence_names_accumulate_in_document_state() {
        let doc = EditingDoc::new(1);
        let empty = doc.encode_state_vector_v1();
        seed_opaque_sequences(&doc, &[], None);
        assert_eq!(doc.encode_state_vector_v1(), empty);
        seed_opaque_sequences(
            &doc,
            &["table".into(), "figure".into(), "table".into()],
            None,
        );
        {
            let txn = doc.yrs_doc().transact();
            assert_eq!(txn.state_vector().get(&doc.yrs_doc().client_id()), 0);
            assert_eq!(
                txn.state_vector()
                    .get(&yrs::ClientID::new(SEQUENCE_METADATA_CLIENT)),
                1
            );
        }
        seed_opaque_sequences(&doc, &["other".into(), "figure".into()], None);
        let before = doc.encode_state_vector_v1();
        seed_opaque_sequences(&doc, &[], None);
        seed_opaque_sequences(
            &doc,
            &["table".into(), "figure".into(), "other".into()],
            None,
        );
        assert_eq!(doc.encode_state_vector_v1(), before);
        doc.begin_opening(Some("opening"));
        let txn = doc.yrs_doc().transact();
        assert_eq!(
            txn.get_map(crate::identity::SESSION)
                .unwrap()
                .get(&txn, OPAQUE_SEQUENCES),
            Some(Out::Any(Any::Array(
                ["figure", "other", "table"].map(Any::from).to_vec().into()
            )))
        );
    }

    #[test]
    fn fresh_seeds_mark_sequence_strings_in_embed_values() {
        for (label, content, present) in [
            ("no sequence", fixture::run("Ordinary text"), false),
            (
                "field instruction",
                r#"<w:fldSimple w:instr=" SEQ Figure "><w:r><w:t>1</w:t></w:r></w:fldSimple>"#
                    .to_owned(),
                true,
            ),
            (
                "image description",
                fixture::image("rIdImage", "SEQUENCE"),
                true,
            ),
            (
                "plain text",
                format!(
                    r#"{}<w:hyperlink w:anchor="top">{}</w:hyperlink>"#,
                    fixture::run("SEQ"),
                    fixture::run("Link")
                ),
                false,
            ),
            ("run boundary payload", fixture::run("SEQ"), true),
        ] {
            let bytes = fixture::Package::new(&fixture::para("00000001", &content))
                .rel("rIdImage", "image", "media/image1.png")
                .bytes();
            let document = EditingDoc::new(1);
            crate::seed_from_docx(&document, &bytes).unwrap();
            let txn = document.yrs_doc().transact();
            assert_eq!(
                txn.get_map(crate::identity::SESSION)
                    .unwrap()
                    .get(&txn, OPAQUE_SEQUENCES),
                present.then(|| Out::Any(Any::Array(Vec::new().into()))),
                "{label}"
            );
        }
    }

    #[test]
    fn a_deleted_link_names_no_sequence() {
        for (tag, text, code, names) in [
            ("ins", "t", "instrText", Some(vec![Any::from("figure")])),
            ("del", "delText", "delInstrText", None),
        ] {
            let mark = |kind| format!(r#"<w:r><w:fldChar w:fldCharType="{kind}"/></w:r>"#);
            let caption = format!(
                r#"<w:{tag} w:id="1" w:author="A"><w:hyperlink w:anchor="top">{}<w:r><w:{code}> SEQ Figure </w:{code}></w:r>{}<w:r><w:{text}>1</w:{text}></w:r>{}</w:hyperlink></w:{tag}>"#,
                mark("begin"),
                mark("separate"),
                mark("end")
            );
            let bytes = fixture::Package::new(&fixture::para("00000001", &caption)).bytes();
            let document = EditingDoc::new(1);
            crate::seed_from_docx(&document, &bytes).unwrap();
            let txn = document.yrs_doc().transact();
            assert_eq!(
                txn.get_map(crate::identity::SESSION)
                    .unwrap()
                    .get(&txn, OPAQUE_SEQUENCES),
                names.map(|names| Out::Any(Any::Array(names.into()))),
                "{tag}"
            );
        }
    }

    #[test]
    fn sequence_marker_reads_final_image_data_urls() {
        let mut parts = fixture::Package::new(&fixture::para(
            "00000001",
            &fixture::image("rIdImage", "Picture"),
        ))
        .rel("rIdImage", "image", "media/image1.png")
        .parts();
        parts
            .iter_mut()
            .find(|(path, _)| path == "word/media/image1.png")
            .unwrap()
            .1
            .extend_from_slice(b"HD\0");
        let bytes = ooxml_opc::rezip_parts(&parts).unwrap();
        let document = EditingDoc::new(1);
        crate::seed_from_docx(&document, &bytes).unwrap();
        let txn = document.yrs_doc().transact();
        assert_eq!(
            txn.get_map(crate::identity::SESSION)
                .unwrap()
                .get(&txn, OPAQUE_SEQUENCES),
            Some(Out::Any(Any::Array(Vec::new().into())))
        );
    }

    #[test]
    fn sequence_marker_keeps_existing_stories_in_the_walk() {
        let bytes =
            fixture::Package::new(&fixture::para("00000001", &fixture::run("Ordinary text")))
                .bytes();
        for (style, present) in [("Normal", false), ("SEQUENCE", true)] {
            let document = EditingDoc::new(1);
            document
                .create_story("existing", "", style, "left")
                .unwrap();
            crate::seed_from_docx(&document, &bytes).unwrap();
            let txn = document.yrs_doc().transact();
            assert_eq!(
                txn.get_map(crate::identity::SESSION)
                    .unwrap()
                    .get(&txn, OPAQUE_SEQUENCES),
                present.then(|| Out::Any(Any::Array(Vec::new().into()))),
                "{style}"
            );
        }
    }

    #[test]
    fn nested_sequence_names_keep_first_seen_order() {
        let field = json!({"type": "complexField", "instruction": "SEQ Outer",
        "structuredCode": {"inline": [
            {"type": "simpleField", "instruction": "sEq \"Figure\""},
            {"type": "complexField", "instruction": "SEQ Table"},
            {"type": "simpleField", "instruction": "SEQ FIGURE"}
        ]},
        "structuredResult": {"inline": [
            {"type": "complexField", "instruction": "SEQ TABLE"},
            {"type": "simpleField", "instruction": "SEQ Other"}
        ]}});
        assert_eq!(nested_sequence_names(&field), ["figure", "table", "other"]);
    }

    #[test]
    fn hyperlink_sequence_names_follow_inline_containers_in_order() {
        let hyperlink = json!({"type": "hyperlink", "children": [], "structuredChildren": [
            {"type": "run", "content": [{"type": "fieldChar", "charType": "begin"}]},
            {"type": "inlineSdt", "content": [
                {"type": "hyperlink", "children": [
                    {"type": "run", "content": [{"type": "instrText", "text": " sEq \"Fig"}]}
                ]},
                {"type": "simpleField", "instruction": "QUOTE", "content": [],
                    "structuredResult": {"inline": [
                        {"type": "run", "content": [{"type": "instrText", "text": "ure\" "}]}
                    ]}
                }
            ]},
            {"type": "complexField", "instruction": "QUOTE", "fieldCode": [], "fieldResult": [],
                "structuredCode": {"inline": [
                    {"type": "run", "content": [
                        {"type": "fieldChar", "charType": "begin"},
                        {"type": "instrText", "text": "SEQ Table"}
                    ]}
                ]},
                "structuredResult": {"inline": [
                    {"type": "run", "content": [{"type": "fieldChar", "charType": "end"}]}
                ]}
            },
            {"type": "run", "content": [
                {"type": "fieldChar", "charType": "separate"},
                {"type": "instrText", "text": "SEQ Ignored"},
                {"type": "fieldChar", "charType": "end"}
            ]}
        ]});
        assert_eq!(hyperlink_sequence_names(&hyperlink), ["table", "figure"]);
    }

    #[test]
    fn nested_sequence_metadata_covers_all_field_views_in_inline_wrappers() {
        let field = json!({
            "type": "complexField", "fieldType": "QUOTE", "instruction": "QUOTE",
            "fieldCode": [], "fieldResult": [],
            "structuredCode": {"inline": []}, "structuredResult": {"inline": []},
            "fieldTree": {"children": [{"result": {"inline": [
                {"type": "simpleField", "fieldType": "SEQ", "instruction": "SEQ Figure", "content": []}
            ]}}]}
        });
        for content in [
            field.clone(),
            json!({"type": "hyperlink", "children": [], "structuredChildren": [field.clone()]}),
            json!({"type": "inlineSdt", "properties": {}, "content": [field]}),
        ] {
            let paragraph = paragraph_units(
                &json!({"type": "paragraph", "content": [content]}),
                &StyleResolver::new(None),
                None,
                &BTreeMap::new(),
            );
            assert_eq!(paragraph.opaque_sequences, ["figure"]);
            for unit in paragraph.units {
                if let UnitContent::Embed { payload, .. } = unit.content {
                    assert!(
                        !serde_json::to_string(&payload)
                            .unwrap()
                            .contains("nestedSequences")
                    );
                }
            }
        }
    }

    fn seed_body(blocks: &[Value]) -> EditingDoc {
        lowered_body(blocks).0
    }

    /// The body seeded from `blocks`, with the sequences the seed keeps cached.
    fn lowered_body(blocks: &[Value]) -> (EditingDoc, Vec<String>) {
        let mut context = LoweringContext {
            package_depth: 0,
            styles: StyleResolver::new(None),
            theme: None,
            source_json: Arc::new(BTreeMap::new()),
            plans: Vec::new(),
            compatibility_mode: 12,
            root: "body".to_owned(),
            paragraphs: Vec::new(),
            opaque_sequences: Vec::new(),
            source: SourceStructure::default(),
            provenance: Provenance::default(),
            locators: HashMap::new(),
        };
        visit_story(
            &mut context,
            "body".to_owned(),
            blocks,
            StoryOptions {
                include_page_breaks: true,
                append_body_tail: false,
                seed_comments: false,
            },
        );
        let document = EditingDoc::new(74101);
        document
            .create_empty_stories(
                &context
                    .plans
                    .iter()
                    .map(|plan| plan.story_id.clone())
                    .collect::<Vec<_>>(),
            )
            .unwrap();
        let batches = context
            .plans
            .into_iter()
            .map(|plan| {
                let (story_id, ops, _) = seed_plan(plan, None).unwrap();
                (story_id, ops)
            })
            .collect();
        document
            .apply_raw_story_batches(batches, &EditCtx::local(String::new(), String::new()))
            .unwrap();
        (document, context.opaque_sequences)
    }

    fn measured_table_column_widths(table: &docx_layout::types::TableBlock) -> Vec<f64> {
        let mut block = docx_layout::types::LayoutBlock::Table(table.clone());
        let config = docx_layout::measure_blocks::MeasurementConfig {
            defaults: json!({"fontFamily": "Arial", "fontSize": 12}),
            ..Default::default()
        };
        let docx_layout::types::BlockExtent::Table(extent) =
            docx_layout::measure_blocks::measure_block(&mut block, 600.0, &config).unwrap()
        else {
            panic!()
        };
        extent.column_widths
    }

    #[test]
    fn seeded_grid_percentages_do_not_become_cell_width_preferences() {
        for formatting in [Value::Null, json!({}), json!({"verticalAlign": "center"})] {
            let table = json!({
                "type": "table", "columnWidths": [1500, 4500],
                "formatting": {"layout": "fixed", "width": {"value": 9000, "type": "dxa"}},
                "rows": [{"type": "tableRow", "cells": [
                    {"type": "tableCell", "formatting": formatting, "content": []},
                    {"type": "tableCell", "formatting": formatting, "content": []}
                ]}]
            });
            let projected = project_table(&table, &StyleResolver::new(None), None, 12);
            for (cell, width) in projected.rows[0].cells.iter().zip([25.0, 75.0]) {
                assert_eq!(cell.attrs.get("width").and_then(Value::as_f64), Some(width));
                assert_eq!(
                    cell.attrs.get("widthType").and_then(Value::as_str),
                    Some("pct")
                );
            }
            let document = seed_body(&[table]);
            let env = crate::bridge::RenderEnv::default();
            let blocks = crate::bridge::yrs_doc_to_layout_blocks(&document, "body", &env).unwrap();
            let docx_layout::types::LayoutBlock::Table(table) = &blocks[0] else {
                panic!()
            };
            for cell in &table.rows[0].cells {
                assert_eq!(cell.width, None);
                assert_eq!(cell.width_value, None);
                assert_eq!(cell.preferred_width, None);
            }
            assert_eq!(measured_table_column_widths(table), vec![150.0, 450.0]);
            document
                .set_column_width(
                    &EditCtx::local("", ""),
                    &crate::CellLoc::new("body", 0, 0, 0),
                    3000.0,
                )
                .unwrap();
            let blocks = crate::bridge::yrs_doc_to_layout_blocks(&document, "body", &env).unwrap();
            let docx_layout::types::LayoutBlock::Table(table) = &blocks[0] else {
                panic!()
            };
            assert_eq!(measured_table_column_widths(table), vec![250.0, 350.0]);
        }
    }

    #[test]
    fn edited_cell_percentages_without_authored_widths_remain_preferences() {
        for formatting in [Value::Null, json!({}), json!({"verticalAlign": "center"})] {
            let document = seed_body(&[json!({
                "type": "table", "columnWidths": [3000, 6000],
                "formatting": {"layout": "fixed", "width": {"value": 9000, "type": "dxa"}},
                "rows": [{"type": "tableRow", "cells": [
                    {"type": "tableCell", "formatting": formatting, "content": []},
                    {"type": "tableCell", "formatting": formatting, "content": []}
                ]}]
            })]);
            for (column, width) in [(0, 1250.0), (1, 3750.0)] {
                document
                    .set_cell_text_format(
                        &EditCtx::local("", ""),
                        &crate::TableRange::cell(crate::CellLoc::new("body", 0, 0, column)),
                        &HashMap::from([
                            ("width".to_owned(), Any::Number(width)),
                            ("widthType".to_owned(), Any::from("pct")),
                        ]),
                    )
                    .unwrap();
            }
            let blocks = crate::bridge::yrs_doc_to_layout_blocks(
                &document,
                "body",
                &crate::bridge::RenderEnv::default(),
            )
            .unwrap();
            let docx_layout::types::LayoutBlock::Table(table) = &blocks[0] else {
                panic!()
            };
            for (cell, width) in table.rows[0].cells.iter().zip([1250.0, 3750.0]) {
                assert_eq!(cell.width_value, Some(width));
                assert_eq!(cell.preferred_width.as_ref().unwrap().value, Some(width));
            }
            assert_eq!(measured_table_column_widths(table), vec![150.0, 450.0]);
        }
    }

    #[test]
    fn full_width_vertical_merge_leaves_no_cell_in_a_blank_continuation_row() {
        let bytes = fixture::Package::new(concat!(
            "<w:tbl><w:tblPr/><w:tblGrid>",
            "<w:gridCol w:w=\"2000\"/><w:gridCol w:w=\"2000\"/>",
            "</w:tblGrid><w:tr><w:tc><w:tcPr><w:gridSpan w:val=\"2\"/>",
            "<w:vMerge w:val=\"restart\"/></w:tcPr>",
            "<w:p><w:r><w:t>Merged</w:t></w:r></w:p></w:tc></w:tr>",
            "<w:tr><w:tc><w:tcPr><w:gridSpan w:val=\"2\"/><w:vMerge/>",
            "</w:tcPr><w:p/></w:tc></w:tr></w:tbl>"
        ))
        .bytes();
        let doc = EditingDoc::new(74105);
        seed_from_docx(&doc, &bytes).unwrap();
        let crate::CanonicalItem::Table { rows, .. } =
            crate::project_story(&doc, "body").unwrap().remove(0)
        else {
            panic!("expected a table");
        };
        assert_eq!(rows[0]["cells"][0]["tcPr"]["rowspan"], 2);
        assert_eq!(rows[0]["cells"][0]["tcPr"]["colspan"], 2);
        assert!(rows[1]["cells"].as_array().unwrap().is_empty());
        assert!(doc.paragraphs("body:t0:r1c0").is_err());
    }

    #[test]
    fn a_blank_full_width_continuation_keeps_its_cell_for_a_tracked_change() {
        for (key, change) in [
            ("cellMarker", "<w:cellIns w:id=\"7\" w:author=\"Ann\"/>"),
            (
                "tcPrChange",
                "<w:tcPrChange w:id=\"7\" w:author=\"Ann\"><w:tcPr><w:gridSpan w:val=\"2\"/></w:tcPr></w:tcPrChange>",
            ),
        ] {
            let bytes = fixture::Package::new(&format!(
                concat!(
                    "<w:tbl><w:tblPr/><w:tblGrid>",
                    "<w:gridCol w:w=\"2000\"/><w:gridCol w:w=\"2000\"/>",
                    "</w:tblGrid><w:tr><w:tc><w:tcPr><w:gridSpan w:val=\"2\"/>",
                    "<w:vMerge w:val=\"restart\"/></w:tcPr><w:p/></w:tc></w:tr>",
                    "<w:tr><w:tc><w:tcPr><w:gridSpan w:val=\"2\"/><w:vMerge/>{}",
                    "</w:tcPr><w:p/></w:tc></w:tr></w:tbl>"
                ),
                change
            ))
            .bytes();
            let doc = EditingDoc::new(74106);
            seed_from_docx(&doc, &bytes).unwrap();
            let crate::CanonicalItem::Table { rows, .. } =
                crate::project_story(&doc, "body").unwrap().remove(0)
            else {
                panic!("expected a table");
            };
            assert!(
                !rows[1]["cells"][0]["tcPr"][key].is_null(),
                "{key}: {rows:?}"
            );
        }
    }

    #[test]
    fn a_full_width_continuation_keeps_its_cell_for_tracked_paragraphs_and_rows() {
        let change = |id: u32, name: &str| format!("<w:{name} w:id=\"{id}\" w:author=\"Ann\"/>");
        let mark = |name| format!("<w:pPr><w:rPr>{}</w:rPr></w:pPr>", change(7, name));
        let row = |id, name| format!("<w:trPr>{}</w:trPr>", change(id, name));
        let format = concat!(
            "<w:pPr><w:jc w:val=\"center\"/>",
            "<w:pPrChange w:id=\"7\" w:author=\"Ann\"><w:pPr/></w:pPrChange></w:pPr>"
        );
        for (owner, covered, paragraph, cells) in [
            (String::new(), String::new(), mark("ins"), 1),
            (String::new(), String::new(), mark("del"), 1),
            (String::new(), String::new(), format.to_owned(), 1),
            (row(1, "del"), String::new(), String::new(), 1),
            (String::new(), row(1, "ins"), String::new(), 1),
            (row(1, "ins"), row(2, "ins"), String::new(), 1),
            (row(1, "ins"), row(1, "ins"), String::new(), 0),
        ] {
            let bytes = fixture::Package::new(&format!(
                concat!(
                    "<w:tbl><w:tblPr/><w:tblGrid><w:gridCol w:w=\"2000\"/></w:tblGrid>",
                    "<w:tr>{}<w:tc><w:tcPr><w:vMerge w:val=\"restart\"/></w:tcPr><w:p/></w:tc></w:tr>",
                    "<w:tr>{}<w:tc><w:tcPr><w:vMerge/></w:tcPr><w:p>{}</w:p></w:tc></w:tr></w:tbl>"
                ),
                owner, covered, paragraph
            ))
            .bytes();
            let doc = EditingDoc::new(74107);
            seed_from_docx(&doc, &bytes).unwrap();
            let crate::CanonicalItem::Table { rows, .. } =
                crate::project_story(&doc, "body").unwrap().remove(0)
            else {
                panic!("expected a table");
            };
            assert_eq!(
                rows[1]["cells"].as_array().unwrap().len(),
                cells,
                "{owner} {covered} {paragraph}"
            );
        }
    }

    #[test]
    fn a_full_width_continuation_joins_only_a_cell_with_the_same_look() {
        let border = |color| json!({"borders": {"bottom": {"style": "single", "size": 8, "color": {"rgb": color}}}});
        let fill = json!({"shading": {"fill": {"rgb": "00FF00"}}});
        for (owner, covered, kept) in [
            (json!({}), json!({}), 0),
            (border("FF0000"), border("FF0000"), 0),
            (border("FF0000"), border("0000FF"), 1),
            (json!({}), border("FF0000"), 1),
            (border("FF0000"), json!({}), 1),
            (fill.clone(), fill.clone(), 0),
            (json!({}), fill, 1),
            (json!({}), json!({"verticalAlign": "center"}), 0),
        ] {
            let row = |merge, look: &Value| {
                let mut formatting = look.clone();
                formatting["vMerge"] = json!(merge);
                json!({"cells": [{"formatting": formatting, "content": []}]})
            };
            let table = json!({"rows": [row("restart", &owner), row("continue", &covered)]});
            assert_eq!(
                super::source_cells(&table)[1].len(),
                kept,
                "{owner} {covered}"
            );
        }
    }

    #[test]
    fn seeding_skips_the_merge_continuations_the_serializer_exempts() {
        type Rows<'a> = &'a [&'a [(u32, Option<&'a str>)]];
        let skipped = |rows: Rows<'_>| {
            let table = json!({
                "type": "table",
                "rows": rows.iter().map(|cells| json!({
                    "type": "tableRow",
                    "cells": cells.iter().map(|(span, merge)| json!({
                        "type": "tableCell",
                        "formatting": {"gridSpan": span, "vMerge": merge},
                        "content": []
                    })).collect::<Vec<_>>()
                })).collect::<Vec<_>>()
            });
            super::source_cells(&table)
                .iter()
                .zip(rows)
                .map(|(kept, cells)| {
                    (0..cells.len())
                        .map(|index| !kept.contains(&index))
                        .collect()
                })
                .collect::<Vec<Vec<bool>>>()
        };
        let cases: [(Rows<'_>, &[&[bool]]); 9] = [
            (
                &[
                    &[(1, Some("restart")), (1, None)],
                    &[(1, Some("continue")), (1, None)],
                ],
                &[&[false, false], &[true, false]],
            ),
            (
                &[&[(1, Some("continue")), (1, None)], &[(1, None), (1, None)]],
                &[&[false, false], &[false, false]],
            ),
            (
                &[&[(1, None), (1, None)], &[(1, Some("continue")), (1, None)]],
                &[&[false, false], &[false, false]],
            ),
            (
                &[
                    &[(1, Some("restart")), (1, None)],
                    &[(1, Some("continue")), (1, None)],
                    &[(1, Some("continue")), (1, None)],
                ],
                &[&[false, false], &[true, false], &[true, false]],
            ),
            (
                &[
                    &[(1, None), (1, Some("restart")), (1, None)],
                    &[(2, None), (1, Some("continue"))],
                    &[(1, None), (1, Some("continue")), (1, None)],
                ],
                &[
                    &[false, false, false],
                    &[false, false],
                    &[false, true, false],
                ],
            ),
            (
                &[&[(2, Some("restart"))], &[(2, Some("continue"))]],
                &[&[false], &[true]],
            ),
            (
                &[&[(1, Some("restart")), (1, None)], &[(2, Some("continue"))]],
                &[&[false, false], &[false]],
            ),
            (
                &[
                    &[(1, Some("restart")), (1, Some("restart"))],
                    &[(1, Some("continue")), (1, Some("continue"))],
                    &[(1, Some("continue")), (1, None)],
                    &[(1, Some("continue")), (1, None)],
                ],
                &[
                    &[false, false],
                    &[true, true],
                    &[false, false],
                    &[false, false],
                ],
            ),
            (
                &[
                    &[(1, Some("restart")), (1, None)],
                    &[(1, Some("continue")), (1, Some("restart"))],
                    &[(1, Some("continue")), (1, Some("continue"))],
                ],
                &[&[false, false], &[true, false], &[false, false]],
            ),
        ];
        for (rows, expected) in cases {
            assert_eq!(skipped(rows), expected, "{rows:?}");
        }
    }

    #[test]
    fn seeded_grid_percentages_follow_horizontal_and_vertical_spans() {
        let document = seed_body(&[json!({
            "type": "table", "columnWidths": [1500, 3000, 4500],
            "formatting": {"layout": "fixed", "width": {"value": 9000, "type": "dxa"}},
            "rows": [
                {"type": "tableRow", "cells": [
                    {"type": "tableCell", "formatting": {"vMerge": "restart"}, "content": []},
                    {"type": "tableCell", "formatting": {"gridSpan": 2}, "content": []}
                ]},
                {"type": "tableRow", "cells": [
                    {"type": "tableCell", "formatting": {"vMerge": "continue"}, "content": []},
                    {"type": "tableCell", "formatting": {"gridSpan": 2}, "content": []}
                ]}
            ]
        })]);
        let blocks = crate::bridge::yrs_doc_to_layout_blocks(
            &document,
            "body",
            &crate::bridge::RenderEnv::default(),
        )
        .unwrap();
        let docx_layout::types::LayoutBlock::Table(table) = &blocks[0] else {
            panic!()
        };
        assert_eq!(table.rows[0].cells[0].row_span, Some(2.0));
        assert_eq!(table.rows[1].cells.len(), 1);
        for cell in table.rows.iter().flat_map(|row| &row.cells) {
            assert_eq!(cell.width_value, None);
            assert_eq!(cell.preferred_width, None);
        }
        assert_eq!(
            measured_table_column_widths(table),
            vec![100.0, 200.0, 300.0]
        );
    }

    #[test]
    fn seeded_cell_percentages_preserve_authored_units() {
        for (values, expected) in [
            ([1250.0, 3750.0], vec![150.0, 450.0]),
            ([25.0, 75.0], vec![297.0, 303.0]),
        ] {
            let document = seed_body(&[json!({
                "type": "table", "columnWidths": [1500, 4500],
                "formatting": {"layout": "fixed", "width": {"value": 9000, "type": "dxa"}},
                "rows": [{"type": "tableRow", "cells": [
                    {"type": "tableCell", "content": [],
                     "formatting": {"width": {"value": values[0], "type": "pct"}}},
                    {"type": "tableCell", "content": [],
                     "formatting": {"width": {"value": values[1], "type": "pct"}}}
                ]}]
            })]);
            let blocks = crate::bridge::yrs_doc_to_layout_blocks(
                &document,
                "body",
                &crate::bridge::RenderEnv::default(),
            )
            .unwrap();
            let docx_layout::types::LayoutBlock::Table(table) = &blocks[0] else {
                panic!()
            };
            for (cell, value) in table.rows[0].cells.iter().zip(values) {
                assert_eq!(cell.width_value, Some(value));
                assert_eq!(cell.preferred_width.as_ref().unwrap().value, Some(value));
            }
            assert_eq!(measured_table_column_widths(table), expected);
        }
    }

    fn rendered(document: &EditingDoc) -> (usize, String) {
        let blocks = crate::bridge::yrs_doc_to_layout_blocks(
            document,
            "body",
            &crate::bridge::RenderEnv::default(),
        )
        .unwrap();
        let json = serde_json::to_string(&blocks).unwrap();
        (blocks.len(), json)
    }

    fn run(text: &str) -> Value {
        json!({"type":"run","content":[{"type":"text","text":text}]})
    }

    fn drawing_run(wrap: &str) -> Value {
        json!({"type":"run","content":[{"type":"drawing","image":{
            "type":"image","rId":"rIdImage",
            "size":{"width":914400,"height":457200},
            "wrap":{"type":wrap}
        }}]})
    }

    fn page_break_run() -> Value {
        json!({"type":"run","content":[{"type":"break","breakType":"page"}]})
    }

    #[test]
    fn anchored_drawing_before_page_break_makes_the_break_leading() {
        let paragraph = json!({"type":"paragraph","content":[
            drawing_run("inFront"),
            page_break_run(),
            run("Version Control Table")
        ]});
        assert_eq!(paragraph_flow_breaks(&paragraph), (Vec::new(), Vec::new()));
        assert!(paragraph_starts_with_page_break(&paragraph));
    }

    #[test]
    fn anchored_drawing_after_a_leading_page_break_stays_on_the_next_page() {
        let paragraph = json!({"type":"paragraph","content":[
            page_break_run(),
            drawing_run("inFront")
        ]});
        assert_eq!(paragraph_flow_breaks(&paragraph), (Vec::new(), Vec::new()));
        assert!(paragraph_starts_with_page_break(&paragraph));
    }

    #[test]
    fn inline_drawing_before_page_break_keeps_the_break_trailing() {
        let paragraph = json!({"type":"paragraph","content":[
            drawing_run("inline"),
            page_break_run(),
            run("Version Control Table")
        ]});
        assert_eq!(
            paragraph_flow_breaks(&paragraph),
            (Vec::new(), vec!["pageBreak"])
        );
        assert!(!paragraph_starts_with_page_break(&paragraph));
    }

    #[test]
    fn anchored_drawing_and_page_break_without_text_stays_trailing() {
        let paragraph = json!({"type":"paragraph","content":[
            drawing_run("inFront"),
            page_break_run()
        ]});
        assert_eq!(
            paragraph_flow_breaks(&paragraph),
            (Vec::new(), vec!["pageBreak"])
        );
        assert!(!paragraph_starts_with_page_break(&paragraph));
    }

    #[test]
    fn page_break_behind_a_linked_page_number_of_two_runs_keeps_its_place() {
        let mark = |kind: &str| format!(r#"<w:r><w:fldChar w:fldCharType="{kind}"/></w:r>"#);
        let bytes = fixture::Package::new(&fixture::para(
            "00000001",
            &format!(
                r#"<w:hyperlink w:anchor="One">{}{}<w:r><w:instrText> PAGEREF One </w:instrText></w:r>{}{}{}{}<w:r><w:br w:type="page"/></w:r>{}</w:hyperlink>"#,
                fixture::run("Intro"),
                mark("begin"),
                mark("separate"),
                fixture::run("4"),
                fixture::run("2"),
                mark("end"),
                fixture::run("Next"),
            ),
        ))
        .bytes();
        let lowered = lower_docx(parse_docx_for_edit(&bytes).unwrap(), None, 0).unwrap();
        let breaks: Vec<_> = lowered
            .read
            .provenance
            .inline
            .iter()
            .filter(|record| matches!(record.content, InlineSource::Break { .. }))
            .map(|record| record.pin.unit)
            .collect();
        assert_eq!(breaks, [6]);
    }

    #[test]
    fn anchored_drawing_before_page_break_keeps_saved_run_order() {
        let anchored = r#"<w:r><w:drawing><wp:anchor relativeHeight="0"><wp:positionH relativeFrom="column"><wp:posOffset>0</wp:posOffset></wp:positionH><wp:positionV relativeFrom="paragraph"><wp:posOffset>0</wp:posOffset></wp:positionV><wp:extent cx="914400" cy="457200"/><wp:wrapNone/><wp:docPr id="1" name="Picture"/><a:graphic><a:graphicData uri="http://schemas.openxmlformats.org/drawingml/2006/picture"><pic:pic><pic:blipFill><a:blip r:embed="rIdImage"/></pic:blipFill><pic:spPr/></pic:pic></a:graphicData></a:graphic></wp:anchor></w:drawing></w:r>"#;
        let bytes = fixture::Package::new(&fixture::para(
            "00000001",
            &format!(
                "{anchored}<w:r><w:br w:type=\"page\"/></w:r>{}",
                fixture::run("Version Control Table")
            ),
        ))
        .rel("rIdImage", "image", "media/image1.png")
        .bytes();
        let lowered = lower_docx(parse_docx_for_edit(&bytes).unwrap(), None, 0).unwrap();
        let breaks: Vec<_> = lowered
            .read
            .provenance
            .inline
            .iter()
            .filter(|record| matches!(record.content, InlineSource::Break { .. }))
            .collect();
        assert_eq!(breaks.len(), 1);
        assert!(matches!(breaks[0].witness, Witness::Leading));
        assert_eq!(breaks[0].pin.unit, 1);
        assert!(lowered.read.provenance.relocated.is_empty());
        let document = EditingDoc::new(74105);
        crate::seed_from_docx(&document, &bytes).unwrap();
        let exported = document
            .export_structured(&crate::structured::ExportOptions::new(
                crate::structured::RevisionView::Accepted,
            ))
            .unwrap();
        let value = serde_json::to_value(&exported.content).unwrap();
        let inlines = value["stories"][0]["blocks"][0]["paragraph"]["inlines"]
            .as_array()
            .unwrap();
        let kinds: Vec<_> = inlines
            .iter()
            .map(|inline| inline["kind"].as_str().unwrap())
            .collect();
        assert_eq!(kinds, ["image", "break", "text"]);
        assert_eq!(inlines[1]["breakType"], json!("page"));
        assert_eq!(inlines[2]["text"], json!("Version Control Table"));
    }

    #[test]
    fn a_field_counting_its_code_and_result_paragraphs_binds_its_code_marks() {
        let data = json!({
            "type":"complexField", "fieldType":"QUOTE", "instruction":"QUOTE x",
            "fieldCode":[], "fieldResult":[],
            "structuredCode":{"inline":[], "blockCount":1},
            "structuredResult":{"inline":[], "blockCount":1}
        });
        let data = Value::String(data.to_string());
        let payload = JsonObject::from([("fieldData".to_owned(), data)]);
        let mut units = [embed_unit("field", payload, &[], 1)];
        let blocks = [
            json!({"type":"paragraph","paraId":"owner","content":[]}),
            json!({"type":"paragraph","paraId":"code","content":[run("Code")]}),
            json!({"type":"paragraph","paraId":"result","content":[run("Result")]}),
        ];
        bind_field_code_blocks(&mut units, "body", &blocks, 0, BlockCursor::default(), 0);
        let UnitContent::Embed { payload, .. } = &units[0].content else {
            panic!("the field is an embed");
        };
        assert_eq!(payload.get("fieldCodeMarks"), Some(&json!(["code"])));
        assert_eq!(payload.get("fieldCodeTarget"), Some(&json!("result")));
    }

    fn block_field(instruction: &str, count: usize) -> Value {
        json!({
            "type":"complexField", "fieldType":"UNKNOWN", "instruction":instruction,
            "fieldCode":[], "fieldResult":[run("Cached first")],
            "structuredResult":{
                "inline":[{"type":"hyperlink","anchor":"bookmark","children":[run("Cached first")]}],
                "blockCount":count
            }
        })
    }

    #[test]
    fn numeric_fields_hide_cached_paragraphs_without_changing_the_story() {
        // `w14:paraId` is optional and plenty of real documents carry none, so
        // the binding cannot key on it.
        for (instruction, para_ids) in [("0", true), ("TOC", true), ("0", false), ("TOC", false)] {
            let id = |name: &str| if para_ids { json!(name) } else { json!(null) };
            let cached =
                json!({"type":"paragraph","paraId":id("cached"),"content":[run("Cached second") ]});
            let end = json!({"type":"paragraph","paraId":id("end"),"content":[]});
            let field = block_field(instruction, 2);
            let document = seed_body(&[
                json!({"type":"paragraph","paraId":id("owner"),"content":[field]}),
                cached,
                end,
                json!({"type":"paragraph","paraId":id("after"),"content":[run("After")]}),
            ]);
            let before = crate::story_checksum(&document, "body").unwrap();
            let (count, output) = rendered(&document);
            let label = format!("{instruction} paraIds={para_ids}");
            assert_eq!(count, if instruction == "0" { 2 } else { 4 }, "{label}");
            assert_eq!(output.contains("Cached"), instruction != "0", "{label}");
            assert!(output.contains("After"), "{label}");
            assert_eq!(
                before,
                crate::story_checksum(&document, "body").unwrap(),
                "{label}"
            );
        }
    }

    #[test]
    fn a_numeric_field_the_preview_leaves_out_releases_its_cached_blocks() {
        let cached = json!({"type":"paragraph","paraId":"cached","content":[run("Cached second")]});
        let end = json!({"type":"paragraph","paraId":"end","content":[]});
        let field = block_field("0", 2);
        let document = seed_body(&[
            json!({"type":"paragraph","paraId":"owner","content":[field]}),
            cached,
            end,
        ]);
        let stamp = Any::Map(Arc::new(HashMap::from([
            ("id".to_owned(), Any::from("9")),
            ("author".to_owned(), Any::from("Ann")),
            ("date".to_owned(), Any::from("2026-09-29T12:00:00Z")),
        ])));
        document
            .apply_raw_ops(
                "body",
                vec![crate::RawOp::Format {
                    index: 0,
                    len: 1,
                    attrs: Attrs::from([(Arc::from("ins"), stamp)]),
                }],
                &crate::EditCtx::local("", ""),
            )
            .unwrap();
        let lower = |env: crate::bridge::RenderEnv| {
            serde_json::to_string(
                &crate::bridge::yrs_doc_to_layout_blocks(&document, "body", &env).unwrap(),
            )
            .unwrap()
        };
        let preview = |decision| {
            lower(crate::bridge::RenderEnv::default().with_revision_preview("9", decision))
        };
        assert!(!lower(crate::bridge::RenderEnv::default()).contains("Cached"));
        assert!(!preview(crate::bridge::RevisionPreview::Accepted).contains("Cached"));
        assert!(preview(crate::bridge::RevisionPreview::Rejected).contains("Cached second"));
    }

    #[test]
    fn numeric_fields_hide_non_paragraph_cached_blocks() {
        for instruction in ["0", "TOC"] {
            let cell = json!({"type":"tableCell","content":[
                json!({"type":"paragraph","content":[run("Cached cell")]})
            ]});
            let table = json!({"type":"table","rows":[{"type":"tableRow","cells":[cell]}]});
            let sdt = json!({"type":"blockSdt","properties":{},"content":[
                json!({"type":"paragraph","content":[run("Cached sdt")]})
            ]});
            let end = json!({"type":"paragraph","content":[]});
            let field = block_field(instruction, 3);
            let document = seed_body(&[
                json!({"type":"paragraph","content":[field]}),
                table,
                sdt,
                end,
                json!({"type":"paragraph","content":[run("After")]}),
            ]);
            let before = crate::story_checksum(&document, "body").unwrap();
            let (count, output) = rendered(&document);
            assert_eq!(
                count,
                if instruction == "0" { 2 } else { 5 },
                "{instruction}"
            );
            assert_eq!(
                output.contains("Cached"),
                instruction != "0",
                "{instruction}"
            );
            assert!(output.contains("After"), "{instruction}");
            assert_eq!(
                before,
                crate::story_checksum(&document, "body").unwrap(),
                "{instruction}"
            );
        }
    }

    #[test]
    fn splitting_a_cached_paragraph_shows_the_authored_half_only() {
        let cached = json!({"type":"paragraph","content":[run("Cached second")]});
        let end = json!({"type":"paragraph","content":[]});
        let document = seed_body(&[
            json!({"type":"paragraph","content":[block_field("0", 2)]}),
            cached,
            end,
            json!({"type":"paragraph","content":[run("After")]}),
        ]);
        assert_eq!(rendered(&document).0, 2);
        // The field embed, the owner's pilcrow, then the cached text: pressing
        // Enter at the end of the cached paragraph and typing into the new one.
        let cached_pilcrow = 2 + "Cached second".encode_utf16().count() as u32;
        let ctx = EditCtx::local("Ada".to_owned(), "2026-01-01T00:00:00Z".to_owned());
        document
            .split_paragraph(&ctx, crate::Position::new("body", cached_pilcrow), None)
            .unwrap();
        document
            .insert_text(
                &ctx,
                crate::Position::new("body", cached_pilcrow + 1),
                "Authored",
                crate::FormatPolicy::Plain,
            )
            .unwrap();
        let (count, output) = rendered(&document);
        assert_eq!(count, 3);
        assert!(output.contains("Authored"));
        assert!(output.contains("After"));
        assert!(!output.contains("Cached"));
    }

    /// The cached result blocks each field of the body binds.
    fn bound_result_blocks(document: &EditingDoc) -> Vec<Option<Any>> {
        field_values(document, "fieldResultBlocks")
    }

    /// The value each field of the body holds under `key`.
    fn field_values(document: &EditingDoc, key: &str) -> Vec<Option<Any>> {
        document
            .story_segments("body")
            .unwrap()
            .into_iter()
            .filter_map(|segment| match segment.content {
                crate::SegmentContent::OtherEmbed { kind, mut payload } if kind == "field" => {
                    Some(payload.remove(key))
                }
                _ => None,
            })
            .collect()
    }

    #[test]
    fn a_spanning_field_records_the_blocks_it_spans_raw_blocks_aside() {
        let document = seed_body(&[
            json!({"type":"paragraph","paraId":"owner","content":[block_field("TOC", 3)]}),
            json!({"type":"paragraph","paraId":"first","content":[run("Entry 2")]}),
            json!({"type":"rawXml","xml":"<x:block/>"}),
            json!({"type":"paragraph","paraId":"second","content":[run("Entry 3")]}),
            json!({"type":"paragraph","paraId":"after","content":[run("After")]}),
        ]);
        let recorded = Any::Array(vec![Any::from("first"), Any::from("second")].into());
        assert_eq!(
            field_values(&document, "fieldSpanBlocks"),
            vec![Some(recorded)]
        );
        assert_eq!(bound_result_blocks(&document), vec![None]);
    }

    #[test]
    fn counts_of_zero_or_past_the_story_bind_nothing() {
        for count in [json!(0), json!(u64::MAX), json!(-1), json!(1e30)] {
            for key in ["structuredCode", "structuredResult"] {
                let mut field = block_field("0", 1);
                field["structuredCode"] = json!({"inline": []});
                field[key]["blockCount"] = count.clone();
                let blocks = [
                    json!({"type":"paragraph","content":[]}),
                    json!({"type":"paragraph","content":[field]}),
                    json!({"type":"paragraph","content":[run("Cached second")]}),
                    json!({"type":"paragraph","content":[]}),
                    json!({"type":"paragraph","content":[run("After")]}),
                ];
                let label = format!("{key} {count}");
                let seeded = std::panic::catch_unwind(|| seed_body(&blocks));
                assert!(seeded.is_ok(), "{label}");
                let document = seeded.unwrap();
                assert_eq!(bound_result_blocks(&document), [None], "{label}");
                assert_eq!(rendered(&document).0, 5, "{label}");
            }
        }
    }

    #[test]
    fn a_numeric_field_holding_copies_of_its_cached_blocks_binds_them_as_a_count_does() {
        let cached = json!({"type":"paragraph","paraId":"cached","content":[run("Cached second")]});
        let end = json!({"type":"paragraph","paraId":"end","content":[]});
        let mut older = block_field("0", 2);
        let result = older["structuredResult"].as_object_mut().unwrap();
        result.remove("blockCount");
        result.insert("blocks".to_owned(), json!([cached.clone(), end.clone()]));
        let seeded = |field: Value| {
            seed_body(&[
                json!({"type":"paragraph","paraId":"owner","content":[field]}),
                cached.clone(),
                end.clone(),
                json!({"type":"paragraph","paraId":"after","content":[run("After")]}),
            ])
        };
        let current = seeded(block_field("0", 2));
        let older = seeded(older);
        assert_eq!(bound_result_blocks(&older), bound_result_blocks(&current));
        assert_eq!(rendered(&older).0, 2);
    }

    #[test]
    fn a_field_holding_copies_of_its_code_and_result_blocks_binds_its_code_marks() {
        let blocks = [
            json!({"type":"paragraph","paraId":"owner","content":[]}),
            json!({"type":"paragraph","paraId":"code","content":[run("Code")]}),
            json!({"type":"paragraph","paraId":"result","content":[run("Result")]}),
        ];
        let data = json!({
            "type":"complexField", "fieldType":"IF", "instruction":"IF 1 = 1",
            "fieldCode":[], "fieldResult":[],
            "structuredCode":{"inline":[], "blocks":[blocks[1].clone()]},
            "structuredResult":{"inline":[], "blocks":[blocks[2].clone()]}
        });
        let data = Value::String(data.to_string());
        let payload = JsonObject::from([("fieldData".to_owned(), data)]);
        let mut units = [embed_unit("field", payload, &[], 1)];
        bind_field_code_blocks(&mut units, "body", &blocks, 0, BlockCursor::default(), 0);
        let UnitContent::Embed { payload, .. } = &units[0].content else {
            panic!("the field is an embed");
        };
        assert_eq!(payload.get("fieldCodeMarks"), Some(&json!(["code"])));
        assert_eq!(payload.get("fieldCodeTarget"), Some(&json!("result")));
    }

    #[test]
    fn a_sequence_in_a_hidden_cached_paragraph_keeps_the_caption_after_it_cached() {
        let sequence = |cached: &str| {
            let mut field = json!({"type":"simpleField","fieldType":"SEQ"});
            field["instruction"] = json!("SEQ Figure");
            field["content"] = json!([run(cached)]);
            field
        };
        let (document, names) = lowered_body(&[
            json!({"type":"paragraph","content":[block_field("0", 2)]}),
            json!({"type":"paragraph","content":[sequence("1")]}),
            json!({"type":"paragraph","content":[]}),
            json!({"type":"paragraph","content":[sequence("2")]}),
        ]);
        seed_opaque_sequences(&document, &names, None);
        let (_, output) = rendered(&document);
        let blocks: Value = serde_json::from_str(&output).unwrap();
        let captions: Vec<_> = blocks
            .as_array()
            .unwrap()
            .iter()
            .flat_map(|block| block["runs"].as_array().cloned().unwrap_or_default())
            .filter(|run| run["instruction"] == "SEQ Figure")
            .map(|run| run["fallback"].clone())
            .collect();
        assert_eq!(captions, [json!("2")]);
    }

    #[test]
    fn cached_nested_field_results_are_visible_without_field_codes() {
        let run = |text: &str| json!({"type":"run", "content":[{"type":"text","text":text}]});
        for instruction in ["AUTOTEXTLIST", "QUOTE"] {
            let inner = json!({"type":"complexField", "instruction":instruction,
                "fieldCode":[run("HIDDEN CODE")], "fieldResult":[run("Sincerely,")]});
            let outer = json!({"type":"complexField", "instruction":instruction,
                "fieldCode":[run("OUTER CODE")], "fieldResult":[run("Before "),run(" After")],
                "structuredResult":{"inline":[run("Before "),inner,run(" After")]}});
            let styles = StyleResolver::new(None);
            let (payload, _) = field_payload(&outer, None, &styles, &BTreeMap::new());
            assert_eq!(payload["displayText"], json!("Before Sincerely, After"));
            assert_eq!(payload["hasCachedResult"], json!(true));

            let mut mixed = outer.clone();
            mixed["structuredResult"]["inline"]
                .as_array_mut()
                .unwrap()
                .extend([
                    json!({"type":"hyperlink", "anchor":"top", "children":[run("Link")]}),
                    json!({"type":"simpleField", "instruction":"QUOTE", "content":[run("Simple")]}),
                ]);
            let units =
                paragraph_units(&json!({"content":[mixed]}), &styles, None, &BTreeMap::new()).units;
            assert!(matches!(&units[0].content, UnitContent::Text(text) if text == "Link"));
            let UnitContent::Embed {
                payload: simple, ..
            } = &units[1].content
            else {
                panic!("expected projected simple field");
            };
            assert_eq!(simple["displayText"], json!("Simple"));
            let UnitContent::Embed { payload: owner, .. } = &units[2].content else {
                panic!("expected complex field owner");
            };
            assert_eq!(owner["displayText"], json!("Before Sincerely, After"));
        }
    }

    fn quote_field(result: Value) -> Value {
        json!({
            "type":"complexField", "fieldType":"QUOTE", "instruction":"QUOTE",
            "fieldCode":[], "fieldResult":[], "structuredResult":{"inline":result}
        })
    }

    #[test]
    fn a_simple_sequence_in_a_complex_result_keeps_later_captions_cached() {
        let sequence = |cached: &str| {
            json!({
                "type":"simpleField", "fieldType":"SEQ", "instruction":"SEQ Figure",
                "content":[run(cached)]
            })
        };
        let owner = quote_field(json!([sequence("4")]));
        let (document, names) = lowered_body(&[
            json!({"type":"paragraph","content":[owner]}),
            json!({"type":"paragraph","content":[sequence("9")]}),
        ]);
        seed_opaque_sequences(&document, &names, None);
        let (_, output) = rendered(&document);
        let blocks: Value = serde_json::from_str(&output).unwrap();
        let captions: Vec<_> = blocks
            .as_array()
            .unwrap()
            .iter()
            .flat_map(|block| block["runs"].as_array().cloned().unwrap_or_default())
            .filter(|run| run["instruction"] == "SEQ Figure")
            .map(|run| run["fallback"].clone())
            .collect();
        assert_eq!(captions, [json!("4"), json!("9")]);
    }

    #[test]
    fn a_hidden_nested_result_run_does_not_enter_the_owner_label() {
        let mut hidden = run("Hidden");
        hidden["formatting"] = json!({"hidden":true});
        let mut inner = quote_field(json!([hidden]));
        inner["fieldResult"] = json!([hidden]);
        let outer = quote_field(json!([inner]));
        let styles = StyleResolver::new(None);
        let (payload, _) = field_payload(&outer, None, &styles, &BTreeMap::new());
        assert_eq!(payload["displayText"], json!(""));
        assert_eq!(payload["hasCachedResult"], json!(false));
    }

    #[test]
    fn three_field_levels_keep_visible_result_text_in_order() {
        let deepest = quote_field(json!([run("C ")]));
        let middle = quote_field(json!([run("B "), deepest, run("D ")]));
        let mut hidden = run("Hidden ");
        hidden["formatting"] = json!({"hidden":true});
        let hidden = quote_field(json!([quote_field(json!([hidden]))]));
        let mut outer = quote_field(json!([run("A "), middle, hidden, run("E")]));
        outer["fieldResult"] = json!([run("A "), run("E")]);
        let styles = StyleResolver::new(None);
        let (payload, _) = field_payload(&outer, None, &styles, &BTreeMap::new());
        assert_eq!(payload["displayText"], json!("A B C D E"));
    }

    #[test]
    fn hidden_nested_field_results_stay_hidden() {
        let hidden = json!({"type":"run", "formatting":{"hidden":true},
            "content":[{"type":"text","text":"Hidden"}]});
        let styles = StyleResolver::new(None);
        for instruction in ["AUTOTEXTLIST", "QUOTE"] {
            let inner = json!({"type":"complexField", "instruction":instruction,
                "fieldResult":[hidden.clone()]});
            for (result, seeded, has_cached_result, visible, shown) in [
                (
                    vec![run("Before "), inner.clone(), run(" After")],
                    "Before  After",
                    true,
                    "Before  After",
                    "Before Hidden After",
                ),
                (vec![inner], "", false, "", "Hidden"),
                (
                    vec![
                        run("Visible"),
                        json!({"type":"complexField", "instruction":instruction,
                    "formatting":{"hidden":true}, "fieldResult":[run("Hidden")]}),
                    ],
                    "VisibleHidden",
                    true,
                    "VisibleHidden",
                    "VisibleHidden",
                ),
                (
                    vec![hidden.clone(), run("Visible")],
                    "HiddenVisible",
                    true,
                    "",
                    "HiddenVisible",
                ),
                (vec![hidden.clone()], "Hidden", true, "", "Hidden"),
            ] {
                let outer = json!({"type":"complexField", "instruction":instruction,
                    "fieldResult":result, "structuredResult":{"inline":result}});
                let (payload, _) = field_payload(&outer, None, &styles, &BTreeMap::new());
                assert_eq!(payload["displayText"], json!(seeded));
                assert_eq!(payload["hasCachedResult"], json!(has_cached_result));
                assert_eq!(field_display_text(&outer, false, false), seeded);
                assert_eq!(field_display_text(&outer, true, false), shown);
                let document = seed_body(&[json!({"type":"paragraph","content":[outer]})]);
                for show_hidden_text in [false, true] {
                    let blocks = crate::bridge::yrs_doc_to_layout_blocks(
                        &document,
                        "body",
                        &crate::bridge::RenderEnv {
                            show_hidden_text,
                            ..Default::default()
                        },
                    )
                    .unwrap();
                    let actual: String = blocks
                        .iter()
                        .filter_map(|block| match block {
                            docx_layout::types::LayoutBlock::Paragraph(paragraph) => {
                                Some(&paragraph.runs)
                            }
                            _ => None,
                        })
                        .flatten()
                        .filter_map(|run| match run {
                            docx_layout::types::Run::Field(field) => field.fallback.as_deref(),
                            _ => None,
                        })
                        .collect();
                    assert_eq!(actual, if show_hidden_text { shown } else { visible });
                }
            }
        }
    }

    #[test]
    fn numeric_field_detection_preserves_formulas_and_named_fields() {
        assert!(numeric_field_instruction(" 123 "));
        for instruction in ["", "= 0", "QUOTE 0", "PAGE", "CustomField", "123abc"] {
            assert!(!numeric_field_instruction(instruction));
        }
    }

    #[test]
    fn a_top_level_field_retains_its_hidden_cached_text_and_mark() {
        let mut hidden = run("Hidden");
        hidden["formatting"] = json!({"hidden":true});
        let mut owner = quote_field(json!([hidden]));
        owner["fieldResult"] = json!([hidden]);
        let styles = StyleResolver::new(None);
        let units =
            paragraph_units(&json!({"content":[owner]}), &styles, None, &BTreeMap::new()).units;
        let UnitContent::Embed { payload, .. } = &units[0].content else {
            panic!("expected field embed");
        };
        assert_eq!(units[0].attrs["hidden"], json!(true));
        assert_eq!(payload["displayText"], json!("Hidden"));
        assert_eq!(payload["hasCachedResult"], json!(true));
    }

    #[test]
    fn a_field_without_nested_fields_keeps_its_first_run_formatting_when_hidden() {
        let mut hidden = run("Hidden");
        hidden["formatting"] = json!({"hidden":true});
        let mut visible = run("Visible");
        visible["formatting"] = json!({"bold":true});
        let result = json!([hidden, visible]);
        let owner = json!({
            "type":"complexField", "fieldType":"QUOTE", "instruction":"QUOTE",
            "fieldCode":[], "fieldResult":result, "structuredResult":{"inline":result}
        });
        let styles = StyleResolver::new(None);
        let units =
            paragraph_units(&json!({"content":[owner]}), &styles, None, &BTreeMap::new()).units;
        let UnitContent::Embed { payload, .. } = &units[0].content else {
            panic!("expected field embed");
        };
        assert_eq!(units[0].attrs.get("hidden"), Some(&json!(true)));
        assert!(!units[0].attrs.contains_key("bold"));
        assert_eq!(payload["displayText"], json!("HiddenVisible"));
    }

    #[test]
    fn a_hidden_first_nested_run_does_not_hide_the_next_run() {
        let mut hidden = run("x");
        hidden["formatting"] = json!({"hidden":true});
        let result = json!([hidden, run("Shown")]);
        let mut inner = quote_field(result.clone());
        inner["fieldResult"] = result;
        inner["formatting"] = hidden["formatting"].clone();
        let styles = StyleResolver::new(None);
        let owner = quote_field(json!([inner]));
        let units =
            paragraph_units(&json!({"content":[owner]}), &styles, None, &BTreeMap::new()).units;
        let UnitContent::Embed { payload, .. } = &units[0].content else {
            panic!("expected field embed");
        };
        assert_eq!(payload["displayText"], json!("Shown"));
    }

    #[test]
    fn a_nested_run_respects_character_style_vanish_and_direct_overrides() {
        let mut hidden = run("Hidden");
        hidden["formatting"] = json!({"styleId":"Concealed"});
        let mut shown = run("Shown");
        shown["formatting"] = json!({"styleId":"Concealed", "hidden":false});
        let result = json!([hidden, shown]);
        let mut inner = quote_field(result.clone());
        inner["fieldResult"] = result;
        inner["formatting"] = hidden["formatting"].clone();
        let owner = quote_field(json!([inner]));
        let styles = StyleResolver::new(Some(
            &json!({"styles":[{"type":"character", "styleId":"Concealed", "rPr":{"hidden":true}}]}),
        ));
        let units =
            paragraph_units(&json!({"content":[owner]}), &styles, None, &BTreeMap::new()).units;
        let UnitContent::Embed { payload, .. } = &units[0].content else {
            panic!("expected field embed");
        };
        assert_eq!(payload["displayText"], json!("Shown"));
    }

    fn quote_field_xml(
        result: &str,
        begin_properties: &str,
        instruction_properties: &str,
    ) -> String {
        format!(
            concat!(
                r#"<w:r>{}<w:fldChar w:fldCharType="begin"/></w:r>"#,
                r#"<w:r>{}<w:instrText> QUOTE </w:instrText></w:r>"#,
                r#"<w:r><w:fldChar w:fldCharType="separate"/></w:r>{}"#,
                r#"<w:r><w:fldChar w:fldCharType="end"/></w:r>"#,
            ),
            begin_properties, instruction_properties, result,
        )
    }

    const VANISH: &str = "<w:rPr><w:vanish/></w:rPr>";
    const DEFAULT_CHARACTER_VANISH: &str = concat!(
        r#"<w:style w:type="character" w:default="1" w:styleId="DefaultParagraphFont">"#,
        "<w:rPr><w:vanish/></w:rPr></w:style>",
    );

    fn seeded_field_payload(content: &str, character_style: &str) -> BTreeMap<String, Any> {
        let bytes = fixture::Package::new(&fixture::para("00000001", content))
            .styles(&format!(
                r#"<w:styles {}>{character_style}</w:styles>"#,
                fixture::NS
            ))
            .bytes();
        let doc = EditingDoc::new(71);
        seed_from_docx(&doc, &bytes).unwrap();
        doc.story_segments("body")
            .unwrap()
            .into_iter()
            .find_map(|segment| match segment.content {
                crate::SegmentContent::OtherEmbed { kind, payload } if kind == "field" => {
                    Some(payload)
                }
                _ => None,
            })
            .unwrap()
    }

    #[test]
    fn nested_field_instruction_formatting_does_not_hide_a_plain_result_run() {
        let inner = quote_field_xml(&fixture::run("Shown"), "", VANISH);
        let owner = quote_field_xml(&inner, "", "");
        let payload = seeded_field_payload(&owner, "");
        assert_eq!(payload["displayText"], Any::from("Shown"));
    }

    #[test]
    fn nested_field_begin_formatting_does_not_hide_a_plain_result_run() {
        let inner = quote_field_xml(&fixture::run("Shown"), VANISH, "");
        let owner = quote_field_xml(&inner, "", "");
        let payload = seeded_field_payload(&owner, "");
        assert_eq!(payload["displayText"], Any::from("Shown"));
    }

    #[test]
    fn a_matching_hidden_begin_and_first_result_respect_the_later_run_style() {
        let result = format!(
            "<w:r>{VANISH}<w:t>First</w:t></w:r>{}",
            fixture::run("Plain")
        );
        let inner = quote_field_xml(&result, VANISH, "");
        let owner = quote_field_xml(&inner, "", "");
        let payload = seeded_field_payload(&owner, "");
        assert_eq!(payload["displayText"], Any::from("Plain"));
        let payload = seeded_field_payload(&owner, DEFAULT_CHARACTER_VANISH);
        assert_eq!(payload["displayText"], Any::from(""));
    }

    #[test]
    fn a_simple_owner_omits_its_hyperlink_result_runs() {
        let inner = quote_field_xml(&fixture::run("Nested"), "", "");
        let owner = format!(
            r#"<w:fldSimple w:instr="QUOTE">{}<w:hyperlink w:anchor="top"><w:r>{VANISH}<w:t>Link</w:t></w:r></w:hyperlink>{inner}{}</w:fldSimple>"#,
            fixture::run("Before "),
            fixture::run(" After"),
        );
        let payload = seeded_field_payload(&owner, "");
        assert_eq!(payload["displayText"], Any::from("Before Nested After"));
    }

    #[test]
    fn nested_results_inherit_default_character_vanish_with_direct_overrides() {
        let result = format!(
            r#"{}<w:r><w:rPr><w:vanish w:val="0"/></w:rPr><w:t>Shown</w:t></w:r>"#,
            fixture::run("Hidden"),
        );
        let inner = quote_field_xml(&result, "", "");
        let owner = quote_field_xml(&inner, "", "");
        let payload = seeded_field_payload(&owner, DEFAULT_CHARACTER_VANISH);
        assert_eq!(payload["displayText"], Any::from("Shown"));
    }

    #[test]
    fn explicitly_named_default_character_vanish_applies_once() {
        let result = concat!(
            r#"<w:r><w:rPr><w:rStyle w:val="DefaultParagraphFont"/></w:rPr><w:t>Hidden</w:t></w:r>"#,
            r#"<w:r><w:rPr><w:rStyle w:val="DefaultParagraphFont"/><w:vanish w:val="0"/></w:rPr><w:t>Shown</w:t></w:r>"#,
        );
        let inner = quote_field_xml(result, "", "");
        let owner = quote_field_xml(&inner, "", "");
        let payload = seeded_field_payload(&owner, DEFAULT_CHARACTER_VANISH);
        assert_eq!(payload["displayText"], Any::from("Shown"));
    }

    #[test]
    fn nested_results_apply_derived_default_character_vanish_once() {
        let styles = format!(
            concat!(
                "{}",
                r#"<w:style w:type="character" w:styleId="Derived"><w:basedOn w:val="DefaultParagraphFont"/></w:style>"#,
                r#"<w:style w:type="character" w:styleId="Leaf"><w:basedOn w:val="Derived"/></w:style>"#,
                r#"<w:style w:type="character" w:styleId="Unrelated"/>"#,
            ),
            DEFAULT_CHARACTER_VANISH,
        );
        for (style_id, direct, expected) in [
            ("Derived", "", ""),
            ("Leaf", "", ""),
            ("Derived", r#"<w:vanish w:val="0"/>"#, "Cached"),
            ("Unrelated", "", ""),
        ] {
            let result = format!(
                r#"<w:r><w:rPr><w:rStyle w:val="{style_id}"/>{direct}</w:rPr><w:t>Cached</w:t></w:r>"#,
            );
            let inner = quote_field_xml(&result, "", "");
            let owner = quote_field_xml(&inner, "", "");
            let payload = seeded_field_payload(&owner, &styles);
            assert_eq!(
                payload["displayText"],
                Any::from(expected),
                "{style_id} {direct}"
            );
        }
    }

    #[test]
    fn nested_results_keep_default_character_vanish_when_derived_style_sets_false() {
        let styles = format!(
            concat!(
                "{}",
                r#"<w:style w:type="character" w:styleId="Derived"><w:basedOn w:val="DefaultParagraphFont"/><w:rPr><w:vanish w:val="0"/></w:rPr></w:style>"#,
            ),
            DEFAULT_CHARACTER_VANISH,
        );
        let result = r#"<w:r><w:rPr><w:rStyle w:val="Derived"/></w:rPr><w:t>Cached</w:t></w:r>"#;
        let inner = quote_field_xml(result, "", "");
        let owner = quote_field_xml(&inner, "", "");
        let payload = seeded_field_payload(&owner, &styles);
        assert_eq!(payload["displayText"], Any::from(""));
    }

    #[test]
    fn an_unprojected_owner_keeps_its_flattened_simple_field_runs() {
        let mut simple_run = run("Simple ");
        simple_run["formatting"] = json!({"hidden":true});
        let mut hidden_nested_run = run("Hidden ");
        hidden_nested_run["formatting"] = json!({"hidden":true});
        let nested = quote_field(json!([hidden_nested_run, run("Nested")]));
        let simple = json!({
            "type":"simpleField", "instruction":"QUOTE", "content":[simple_run],
            "structuredResult":{"inline":[simple_run,nested]}
        });
        let mut owner = quote_field(json!([run("Before "), simple, run(" After")]));
        owner["fieldResult"] = json!([run("Before "), simple_run, run(" After")]);
        let paragraph = json!({"type":"paragraph", "content":[{
            "type":"inlineSdt", "properties":{}, "content":[owner]
        }]});
        let styles = StyleResolver::new(None);
        let units = paragraph_units(&paragraph, &styles, None, &BTreeMap::new()).units;
        let UnitContent::Embed { payload, .. } = &units[0].content else {
            panic!("expected content control embed");
        };
        let field = &payload["content"][0]["payload"];
        assert_eq!(field["displayText"], json!("Before Simple Nested After"));
        assert_eq!(field["hasCachedResult"], json!(true));
    }

    #[test]
    fn projected_hyperlinks_keep_nested_field_results_from_skipped_controls() {
        let cached = format!(
            "<w:r>{VANISH}<w:t>Hidden</w:t></w:r>{}",
            fixture::run("Nested")
        );
        let nested = quote_field_xml(&cached, "", "");
        let result = format!(
            r#"{}<w:hyperlink w:anchor="top">{}<w:sdt><w:sdtPr/><w:sdtContent>{nested}</w:sdtContent></w:sdt></w:hyperlink>{}"#,
            fixture::run("Before "),
            fixture::run("Link"),
            fixture::run(" After"),
        );
        let owner = quote_field_xml(&result, "", "");
        let document = EditingDoc::new(71);
        let bytes = fixture::Package::new(&fixture::para("00000001", &owner)).bytes();
        seed_from_docx(&document, &bytes).unwrap();
        let payload = document
            .story_segments("body")
            .unwrap()
            .into_iter()
            .find_map(|segment| match segment.content {
                crate::SegmentContent::OtherEmbed { kind, payload } if kind == "field" => {
                    Some(payload)
                }
                _ => None,
            })
            .unwrap();
        assert_eq!(payload["displayText"], Any::from("Before Nested After"));

        for (show_hidden_text, expected) in [
            (false, "Before Nested After"),
            (true, "Before HiddenNested After"),
        ] {
            let blocks = crate::bridge::yrs_doc_to_layout_blocks(
                &document,
                "body",
                &crate::bridge::RenderEnv {
                    show_hidden_text,
                    ..Default::default()
                },
            )
            .unwrap();
            let docx_layout::types::LayoutBlock::Paragraph(paragraph) = &blocks[0] else {
                panic!("expected paragraph");
            };
            let [
                docx_layout::types::Run::Text(link),
                docx_layout::types::Run::Field(field),
            ] = paragraph.runs.as_slice()
            else {
                panic!("expected projected link and owner field");
            };
            assert_eq!(link.text, "Link");
            assert_eq!(field.fallback.as_deref(), Some(expected));
        }
    }

    #[test]
    fn nested_complex_results_do_not_set_the_owner_cache_flag() {
        let inner = quote_field_xml(&fixture::run("Nested"), "", "");
        let owner = quote_field_xml(&inner, "", "");
        let payload = seeded_field_payload(&owner, "");
        assert_eq!(payload["displayText"], Any::from("Nested"));
        assert_eq!(payload["hasCachedResult"], Any::Bool(false));
    }

    #[test]
    fn next_paragraph_style_follows_w_next_to_another_paragraph_style() {
        let styles = StyleResolver::new(Some(&json!({"styles":[
            {"type":"paragraph","styleId":"Normal","default":true,"next":"Normal"},
            {"type":"paragraph","styleId":"Heading1","next":"Normal"},
            {"type":"paragraph","styleId":"Heading2"},
            {"type":"paragraph","styleId":"Quote","next":"Emphasis"},
            {"type":"character","styleId":"Emphasis"},
            {"type":"paragraph","styleId":"Body","next":"Missing"},
            {"type":"paragraph","styleId":"Default","next":"Heading2"}
        ]})));
        assert_eq!(
            styles.next_paragraph_style(Some("Heading1")).as_deref(),
            Some("Normal")
        );
        assert_eq!(
            styles.next_paragraph_style(Some("Default")).as_deref(),
            Some("Heading2")
        );
        for id in [
            Some("Normal"),
            Some("Heading2"),
            Some("Quote"),
            Some("Body"),
            Some("Unknown"),
            None,
        ] {
            assert_eq!(styles.next_paragraph_style(id), None, "{id:?}");
        }
    }

    #[test]
    fn complex_field_results_keep_hyperlink_units_and_style() {
        let link = json!({"type":"hyperlink","anchor":"_Toc1","children":[{"type":"run","formatting":{"styleId":"Hyperlink"},"content":[{"type":"text","text":"Heading"}]}]});
        let value = json!({"type":"complexField","fieldType":"TOC","instruction":"TOC", "fieldCode":[], "fieldResult":link["children"], "structuredResult":{"inline":[link, {"type":"simpleField","fieldType":"PAGE","instruction":" PAGE ","content":[{"type":"run","content":[{"type":"text","text":"1"}]}]}]}});
        let styles = StyleResolver::new(Some(
            &json!({"styles":[{"type":"character","styleId":"Hyperlink","rPr":{"color":{"rgb":"0563C1"}}}]}),
        ));
        let units =
            paragraph_units(&json!({"content":[value]}), &styles, None, &BTreeMap::new()).units;
        assert!(matches!(&units[0].content, UnitContent::Text(text) if text == "Heading"));
        assert_eq!(units[0].attrs["hyperlink"]["href"], json!("#_Toc1"));
        assert_eq!(units[0].attrs["textColor"]["rgb"], json!("0563C1"));
        let UnitContent::Embed {
            payload: nested, ..
        } = &units[1].content
        else {
            panic!("missing nested field")
        };
        assert_eq!(nested["fieldType"], json!("PAGE"));
        let UnitContent::Embed { payload, .. } = &units[2].content else {
            panic!("missing field")
        };
        assert_eq!(payload["displayText"], json!(""));
        assert!(
            payload["fieldData"]
                .as_str()
                .unwrap()
                .contains("structuredResult")
        );
    }

    #[test]
    fn run_inheritance_is_what_seeding_gives_an_unformatted_run() {
        let definitions = json!({
            "docDefaults": { "rPr": { "fontFamily": { "ascii": "DejaVu Sans" }, "fontSize": 22 } },
            "styles": [
                { "type": "paragraph", "styleId": "Normal", "default": true },
                { "type": "paragraph", "styleId": "Heading1", "rPr": { "bold": true, "fontSize": 32 } },
                { "type": "character", "styleId": "Link", "name": "Hyperlink",
                  "rPr": { "color": { "rgb": "0563C1" }, "underline": { "style": "single" } } }
            ]
        });
        let styles = StyleResolver::new(Some(&definitions));
        let inheritance = RunInheritance::new(Some(&definitions));
        let styled = |id: Option<&str>| id.map_or_else(|| json!({}), |id| json!({ "styleId": id }));
        for (paragraph_style, run_style) in [
            (None, None),
            (Some("Heading1"), None),
            (Some("Heading1"), Some("Link")),
            (Some("Missing"), Some("Missing")),
        ] {
            let paragraph = json!({
                "type": "paragraph",
                "formatting": styled(paragraph_style),
                "content": [{
                    "type": "run",
                    "formatting": styled(run_style),
                    "content": [{ "type": "text", "text": "x" }]
                }]
            });
            let units = paragraph_units(&paragraph, &styles, None, &BTreeMap::new()).units;
            let mut seeded = units[0].attrs.clone();
            seeded.remove("runStyle");
            assert_eq!(inheritance.run_attrs(paragraph_style, run_style), seeded);
        }
        let linked = inheritance.run_attrs(Some("Heading1"), Some("Link"));
        assert_eq!(linked["bold"], json!(true));
        assert_eq!(linked["fontSize"]["size"], json!(32));
        assert_eq!(linked["textColor"]["inheritedHyperlink"], json!(true));
    }

    #[test]
    fn save_inheritance_reads_table_seeding_without_leaking_cell_paragraph_defaults() {
        let definitions = json!({
            "docDefaults": {
                "pPr": { "spaceBefore": 20, "spaceAfter": 160, "lineSpacing": 259 },
                "rPr": { "fontSize": 22 }
            },
            "styles": [
                { "type": "paragraph", "styleId": "Normal", "default": true },
                { "type": "paragraph", "styleId": "Heading", "pPr": { "spaceAfter": 80 } },
                { "type": "table", "styleId": "Grid",
                  "pPr": { "spaceAfter": 0, "lineSpacing": 240 },
                  "tblPr": {
                      "borders": { "top": { "style": "single", "size": 4 } },
                      "cellMargins": { "left": { "value": 108, "type": "dxa" } }
                  },
                  "tblStylePr": [
                      { "type": "firstRow", "pPr": { "spaceBefore": 40 } }
                  ]
                }
            ]
        });
        let table = json!({
            "type": "table",
            "formatting": { "styleId": "Grid", "look": { "firstRow": true } },
            "rows": [{ "cells": [{ "type": "tableCell", "content": [] }] }]
        });
        let mut inheritance = RunInheritance::new(Some(&definitions));
        let baseline = inheritance.table_attrs(&table);
        assert_eq!(baseline["attributes"]["cellMargins"]["left"], json!(108));
        assert!(baseline["attributes"]["_originalFormatting"]["cellMargins"].is_null());
        let cell = &baseline["rows"][0][0];
        assert_eq!(cell["attributes"]["borders"]["top"]["size"], json!(4));
        assert!(cell["attributes"]["_originalFormatting"]["borders"].is_null());
        let extra = Some(cell["paragraphFormatting"].clone());
        let paragraph = inheritance
            .paragraph_formatting(None, extra.clone())
            .unwrap();
        assert_eq!(paragraph["spaceBefore"], json!(40));
        assert_eq!(paragraph["spaceAfter"], json!(0));
        assert_eq!(paragraph["lineSpacing"], json!(240));
        let styled = inheritance
            .paragraph_formatting(Some("Heading"), extra)
            .unwrap();
        assert_eq!(styled["spaceAfter"], json!(80));
        let body = inheritance.paragraph_formatting(None, None).unwrap();
        assert_eq!(body["spaceBefore"], json!(20));
        assert_eq!(body["spaceAfter"], json!(160));
        assert_eq!(
            inheritance.run_attrs(None, None)["fontSize"]["size"],
            json!(22)
        );
    }

    fn conditional_cells(look: Value) -> Vec<Vec<Value>> {
        let line = |color: &str| json!({ "style": "single", "size": 8, "color": { "rgb": color } });
        let fill = |color: &str| json!({ "fill": { "rgb": color } });
        let definitions = json!({
            "styles": [{
                "type": "table", "styleId": "Shaded",
                "tblPr": { "styleRowBandSize": 1, "borders": { "insideH": line("000000") } },
                "tblStylePr": [
                    { "type": "firstRow", "tcPr": {
                        "shading": fill("FF0000"),
                        "borders": { "bottom": line("FF0000"), "insideV": { "style": "nil" } }
                    } },
                    { "type": "firstCol", "tcPr": {
                        "shading": fill("00FF00"), "borders": { "insideH": line("00FF00") }
                    } },
                    { "type": "band1Horz", "tcPr": { "shading": fill("0000FF") } },
                    { "type": "band2Horz", "tcPr": { "borders": { "top": line("888888") } } }
                ]
            }]
        });
        let rows: Vec<Value> = (0..4)
            .map(|row| {
                let cells: Vec<Value> = (0..3)
                    .map(|column| {
                        let mut cell = json!({ "type": "tableCell", "content": [] });
                        if (row, column) == (2, 1) {
                            cell["formatting"] = json!({ "shading": fill("ABCDEF") });
                        }
                        cell
                    })
                    .collect();
                json!({ "cells": cells })
            })
            .collect();
        let mut table = json!({
            "type": "table",
            "formatting": { "styleId": "Shaded" },
            "rows": rows
        });
        if !look.is_null() {
            table["formatting"]["look"] = look;
        }
        seeded_cells(&definitions, &table)
    }

    fn seeded_cells(definitions: &Value, table: &Value) -> Vec<Vec<Value>> {
        let baseline = RunInheritance::new(Some(definitions)).table_attrs(table);
        baseline["rows"]
            .as_array()
            .unwrap()
            .iter()
            .map(|row| {
                row.as_array()
                    .unwrap()
                    .iter()
                    .map(|cell| cell["attributes"].clone())
                    .collect()
            })
            .collect()
    }

    #[test]
    fn row_breaks_use_whole_table_before_row_overrides() {
        let styles = StyleResolver::new(Some(&json!({
            "styles": [{
                "type": "table", "styleId": "Test",
                "tblStylePr": [
                    { "type": "firstRow", "trPr": { "cantSplit": false } },
                    { "type": "wholeTable", "trPr": { "cantSplit": true } },
                    { "type": "lastCol", "trPr": { "cantSplit": false } }
                ]
            }]
        })));
        let table = json!({
            "formatting": {"styleId":"Test","look":{"firstRow":true,"lastColumn":true}},
            "rows": [{"cells":[{}]}, {"cells":[{}]}]
        });
        let style = super::UnseededTableStyle {
            styles: &styles,
            columns: super::table_column_count(&table),
            edge_columns: super::row_total_columns(&table),
            table,
            theme: None,
        };
        assert!(!style.turns_on("trPr", "cantSplit", 0, 0, 1, 1));
        assert!(style.turns_on("trPr", "cantSplit", 1, 0, 1, 1));
    }

    #[test]
    fn no_wrap_uses_absolute_grid_columns_after_a_row_skip() {
        let styles = StyleResolver::new(Some(&json!({
            "styles": [{
                "type": "table", "styleId": "Test",
                "tblStylePr": [
                    { "type": "lastCol", "tcPr": { "noWrap": true } }
                ]
            }]
        })));
        let table = json!({
            "formatting": {"styleId":"Test","look":{"firstRow":true,"lastColumn":true}},
            "rows": [{"formatting":{"gridBefore":1},"cells":[{},{}]}]
        });
        let style = super::UnseededTableStyle {
            styles: &styles,
            columns: super::table_column_count(&table),
            edge_columns: super::row_total_columns(&table),
            table,
            theme: None,
        };
        assert!(!style.turns_on("tcPr", "noWrap", 0, 1, 2, 1));
        assert!(style.turns_on("tcPr", "noWrap", 0, 2, 3, 1));
        assert!(style.turns_on("tcPr", "noWrap", 0, 1, 3, 1));
    }

    #[test]
    fn table_style_conditional_parts_shade_and_border_their_regions() {
        let cells = conditional_cells(Value::Null);
        let fill = |row: usize, column: usize| cells[row][column]["backgroundColor"].clone();
        let edge = |row: usize, column: usize, side: &str| {
            cells[row][column]["borders"][side]["color"]["rgb"].clone()
        };
        assert_eq!(fill(0, 0), json!("FF0000"));
        assert_eq!(fill(0, 1), json!("FF0000"));
        assert_eq!(fill(1, 0), json!("00FF00"));
        assert_eq!(fill(1, 1), json!("0000FF"));
        assert_eq!(fill(2, 1), json!("ABCDEF"));
        assert_eq!(cells[2][1]["_originalResolvedFill"], json!("ABCDEF"));
        assert!(fill(2, 2).is_null());
        assert_eq!(fill(3, 1), json!("0000FF"));
        assert_eq!(cells[1][1]["_originalResolvedFill"], json!("0000FF"));

        assert_eq!(edge(0, 0, "bottom"), json!("FF0000"));
        assert_eq!(cells[0][1]["borders"]["right"]["style"], json!("nil"));
        assert_eq!(edge(1, 0, "bottom"), json!("00FF00"));
        assert_eq!(edge(2, 0, "top"), json!("00FF00"));
        assert_eq!(edge(1, 1, "top"), json!("000000"));
        assert_eq!(edge(2, 2, "top"), json!("888888"));
        assert_eq!(edge(3, 0, "bottom"), Value::Null);
        assert!(cells[2][1]["_originalFormatting"]["borders"].is_null());
    }

    #[test]
    fn table_look_turns_conditional_cell_regions_off() {
        let cells = conditional_cells(json!({ "firstRow": true, "noHBand": true }));
        assert_eq!(cells[0][0]["backgroundColor"], json!("FF0000"));
        for (row, column) in [(1, 0), (1, 1), (2, 2), (3, 1)] {
            assert!(cells[row][column]["backgroundColor"].is_null());
        }
        assert_eq!(
            cells[1][0]["borders"]["bottom"]["color"]["rgb"],
            json!("000000")
        );
        assert_eq!(
            cells[2][2]["borders"]["top"]["color"]["rgb"],
            json!("000000")
        );
    }

    #[test]
    fn direct_shading_element_replaces_style_shading() {
        let definitions = json!({
            "styles": [{
                "type": "table", "styleId": "Shaded",
                "tblStylePr": [
                    { "type": "firstRow", "tcPr": { "shading": { "fill": { "rgb": "0000FF" } } } }
                ]
            }]
        });
        let cell = |shading: Value| json!({ "type": "tableCell", "formatting": { "shading": shading }, "content": [] });
        let nil = cell(json!({ "pattern": "nil" }));
        let solid = cell(json!({
            "pattern": "solid", "color": { "rgb": "FF0000" }, "fill": { "auto": true }
        }));
        let plain = json!({ "type": "tableCell", "content": [] });
        let table = json!({
            "type": "table",
            "formatting": { "styleId": "Shaded", "look": { "firstRow": true } },
            "rows": [{ "cells": [nil, solid, plain] }]
        });
        let cells = seeded_cells(&definitions, &table);
        assert!(cells[0][0]["backgroundColor"].is_null());
        assert_eq!(cells[0][1]["backgroundColor"], json!("FF0000"));
        assert_eq!(cells[0][2]["backgroundColor"], json!("0000FF"));
    }

    #[test]
    fn solid_shading_takes_its_pattern_colour_black_when_automatic() {
        let definitions = json!({
            "styles": [{
                "type": "table", "styleId": "Solid",
                "tblStylePr": [
                    { "type": "firstRow", "tcPr": { "shading": {
                        "pattern": "solid", "color": { "auto": true }, "fill": { "rgb": "0000FF" }
                    } } },
                    { "type": "lastRow", "tcPr": { "shading": {
                        "pattern": "solid", "fill": { "rgb": "0000FF" }
                    } } }
                ]
            }]
        });
        let cell = |shading: Value| json!({ "type": "tableCell", "formatting": { "shading": shading }, "content": [] });
        let plain = || json!({ "type": "tableCell", "content": [] });
        let table = json!({
            "type": "table",
            "formatting": { "styleId": "Solid", "look": { "firstRow": true, "lastRow": true } },
            "rows": [
                { "cells": [plain(), plain(), plain(), plain()] },
                { "cells": [
                    cell(json!({ "pattern": "solid", "color": { "auto": true }, "fill": { "rgb": "FFFF00" } })),
                    cell(json!({ "pattern": "solid", "fill": { "rgb": "FFFF00" } })),
                    cell(json!({ "pattern": "solid", "color": { "rgb": "FF0000" }, "fill": { "rgb": "FFFF00" } })),
                    cell(json!({ "pattern": "clear", "color": { "auto": true }, "fill": { "rgb": "00FF00" } }))
                ] },
                { "cells": [plain(), plain(), plain(), plain()] }
            ]
        });
        let cells = seeded_cells(&definitions, &table);
        let fills = |row: usize| {
            cells[row]
                .iter()
                .map(|cell| cell["backgroundColor"].clone())
                .collect::<Vec<_>>()
        };
        assert_eq!(fills(0), vec![json!("000000"); 4]);
        assert_eq!(
            fills(1),
            vec![
                json!("000000"),
                json!("000000"),
                json!("FF0000"),
                json!("00FF00")
            ]
        );
        assert_eq!(fills(2), vec![json!("000000"); 4]);
    }

    #[test]
    fn vertically_merged_cell_takes_its_region_bottom_border() {
        let definitions = json!({
            "styles": [{
                "type": "table", "styleId": "Edged",
                "tblStylePr": [{ "type": "firstCol", "tcPr": { "borders": {
                    "bottom": { "style": "single", "size": 8, "color": { "rgb": "0000FF" } },
                    "insideH": { "style": "nil" }
                } } }]
            }]
        });
        let cell = |merge: Option<&str>| match merge {
            Some(merge) => {
                json!({ "type": "tableCell", "formatting": { "vMerge": merge }, "content": [] })
            }
            None => json!({ "type": "tableCell", "content": [] }),
        };
        let table = json!({
            "type": "table",
            "formatting": { "styleId": "Edged", "look": { "firstColumn": true } },
            "rows": [
                { "cells": [cell(None), cell(None)] },
                { "cells": [cell(Some("restart")), cell(None)] },
                { "cells": [cell(Some("continue")), cell(None)] }
            ]
        });
        let cells = seeded_cells(&definitions, &table);
        assert_eq!(cells[1][0]["rowspan"], json!(2));
        assert_eq!(
            cells[1][0]["borders"]["bottom"]["color"]["rgb"],
            json!("0000FF")
        );
    }

    fn styled_cells(style: Value, look: Value, rows: usize, columns: usize) -> Vec<Vec<Value>> {
        let cells = vec![json!({ "type": "tableCell", "content": [] }); columns];
        let rows: Vec<Value> = (0..rows)
            .map(|_| json!({ "cells": cells.clone() }))
            .collect();
        let style_id = style["styleId"].clone();
        let table = json!({
            "type": "table",
            "formatting": { "styleId": style_id, "look": look },
            "rows": rows
        });
        seeded_cells(&json!({ "styles": [style] }), &table)
    }

    fn first_column_fills(cells: &[Vec<Value>]) -> Vec<Value> {
        cells
            .iter()
            .map(|row| row[0]["backgroundColor"].clone())
            .collect()
    }

    fn shading_part(region: &str, color: &str) -> Value {
        json!({ "type": region, "tcPr": { "shading": { "fill": { "rgb": color } } } })
    }

    fn edge_style() -> Value {
        json!({
            "type": "table", "styleId": "Edges",
            "tblStylePr": [shading_part("firstRow", "FF0000"), shading_part("lastRow", "0000FF")]
        })
    }

    #[test]
    fn table_look_named_flags_ignore_the_hex_mask() {
        let cells = styled_cells(
            edge_style(),
            json!({ "value": "04A0", "lastRow": true }),
            3,
            1,
        );
        assert_eq!(
            first_column_fills(&cells),
            vec![Value::Null, Value::Null, json!("0000FF")]
        );
    }

    #[test]
    fn table_look_hex_mask_applies_without_named_flags() {
        let cells = styled_cells(edge_style(), json!({ "value": "04A0" }), 3, 1);
        assert_eq!(
            first_column_fills(&cells),
            vec![json!("FF0000"), Value::Null, Value::Null]
        );
    }

    fn banded_style(band_size: Option<u32>) -> Value {
        let mut style = json!({
            "type": "table", "styleId": "Banded",
            "tblStylePr": [shading_part("band1Horz", "D3DFEE")]
        });
        if let Some(size) = band_size {
            style["tblPr"] = json!({ "styleRowBandSize": size });
        }
        style
    }

    #[test]
    fn absent_row_band_size_applies_no_horizontal_banding() {
        let cells = styled_cells(banded_style(None), json!({ "noVBand": true }), 3, 1);
        assert_eq!(first_column_fills(&cells), vec![Value::Null; 3]);
    }

    #[test]
    fn explicit_row_band_size_of_one_bands_alternate_rows() {
        let cells = styled_cells(banded_style(Some(1)), json!({ "noVBand": true }), 3, 1);
        assert_eq!(
            first_column_fills(&cells),
            vec![json!("D3DFEE"), Value::Null, json!("D3DFEE")]
        );
    }

    #[test]
    fn whole_table_part_shading_does_not_reach_cells() {
        let style = json!({
            "type": "table", "styleId": "Whole",
            "tblStylePr": [shading_part("wholeTable", "00FF00")]
        });
        let cells = styled_cells(style, json!({ "noHBand": true, "noVBand": true }), 2, 2);
        let fills: Vec<Value> = cells
            .iter()
            .flatten()
            .map(|cell| cell["backgroundColor"].clone())
            .collect();
        assert_eq!(fills, vec![Value::Null; 4]);
    }

    #[test]
    fn absent_column_band_size_applies_no_vertical_banding() {
        let style = json!({
            "type": "table", "styleId": "Columns",
            "tblStylePr": [shading_part("band1Vert", "D3DFEE")]
        });
        let cells = styled_cells(style, json!({ "noHBand": true }), 1, 3);
        let fills: Vec<Value> = cells[0]
            .iter()
            .map(|cell| cell["backgroundColor"].clone())
            .collect();
        assert_eq!(fills, vec![Value::Null; 3]);
    }

    #[test]
    fn whole_table_part_paragraph_formatting_does_not_reach_cells() {
        let definitions = json!({
            "styles": [{
                "type": "table", "styleId": "Spaced",
                "tblStylePr": [{ "type": "wholeTable", "pPr": { "spaceAfter": 777 } }]
            }]
        });
        let table = json!({
            "type": "table",
            "formatting": { "styleId": "Spaced", "look": { "noHBand": true, "noVBand": true } },
            "rows": [{ "cells": [{ "type": "tableCell", "content": [] }] }]
        });
        let baseline = RunInheritance::new(Some(&definitions)).table_attrs(&table);
        assert!(baseline["rows"][0][0]["paragraphFormatting"]["spaceAfter"].is_null());
    }

    #[test]
    fn style_level_cell_borders_do_not_reach_cells() {
        let line = json!({ "style": "single", "size": 8, "color": { "rgb": "0000FF" } });
        let style = json!({
            "type": "table", "styleId": "Boxed",
            "tcPr": { "borders": { "top": line, "bottom": line, "left": line, "right": line } }
        });
        let cells = styled_cells(style, json!({ "noHBand": true, "noVBand": true }), 2, 2);
        let edges: Vec<Value> = cells
            .iter()
            .flatten()
            .map(|cell| json!([cell["borders"]["top"], cell["borders"]["left"]]))
            .collect();
        assert_eq!(edges, vec![json!([null, null]); 4]);
    }

    #[test]
    fn band_nil_borders_keep_the_table_outer_edge() {
        let line = json!({ "style": "single", "size": 8, "color": { "rgb": "000000" } });
        let nil = json!({ "style": "nil" });
        let style = json!({
            "type": "table", "styleId": "Ruled",
            "tblPr": {
                "styleRowBandSize": 1,
                "borders": { "top": line, "bottom": line, "left": line, "right": line }
            },
            "tblStylePr": [
                { "type": "band1Horz", "tcPr": { "borders": { "top": nil, "bottom": nil } } },
                { "type": "firstCol", "tcPr": { "borders": { "bottom": nil } } }
            ]
        });
        let look = json!({
            "firstRow": false, "lastRow": false, "firstColumn": true, "noVBand": true
        });
        let cells = styled_cells(style, look, 3, 3);
        let size = |row: usize, column: usize, side: &str| {
            cells[row][column]["borders"][side]["size"].clone()
        };
        assert_eq!(size(2, 1, "bottom"), json!(8));
        assert_eq!(size(2, 2, "bottom"), json!(8));
        assert!(size(2, 0, "bottom").is_null());
        assert_eq!(size(0, 1, "top"), json!(8));
        assert_eq!(size(0, 2, "top"), json!(8));
    }

    #[test]
    fn a_three_line_table_draws_its_header_rule() {
        let rule =
            |size: u32| json!({ "style": "single", "size": size, "color": { "rgb": "000000" } });
        let style = json!({
            "type": "table", "styleId": "ThreeLine",
            "tblPr": { "borders": { "top": rule(12), "bottom": rule(12) } },
            "tblStylePr": [
                { "type": "firstRow", "tcPr": { "borders": { "bottom": rule(4) } } }
            ]
        });
        let look = json!({
            "firstRow": true, "lastRow": false, "firstColumn": false, "noVBand": true
        });
        let cells = styled_cells(style, look, 2, 2);
        let size = |row: usize, column: usize, side: &str| {
            cells[row][column]["borders"][side]["size"].clone()
        };
        for column in 0..2 {
            assert_eq!(size(0, column, "top"), json!(12));
            assert_eq!(size(0, column, "bottom"), json!(4));
            assert!(size(1, column, "top").is_null());
            assert_eq!(size(1, column, "bottom"), json!(12));
        }
    }

    fn band_style(borders: Value, regions: [&str; 2], sides: Value) -> Value {
        let parts: Vec<Value> = regions
            .iter()
            .map(|region| json!({ "type": region, "tcPr": { "borders": sides } }))
            .collect();
        json!({ "styles": [{
            "type": "table", "styleId": "Bands",
            "tblPr": { "styleRowBandSize": 1, "styleColBandSize": 1, "borders": borders },
            "tblStylePr": parts
        }] })
    }

    fn row_band_look() -> Value {
        json!({
            "firstRow": false, "lastRow": false, "firstColumn": false, "lastColumn": false,
            "noVBand": true
        })
    }

    fn merged_cell(merge: &str) -> Value {
        json!({ "type": "tableCell", "formatting": { "vMerge": merge }, "content": [] })
    }

    #[test]
    fn a_band_clears_the_bottom_of_a_merged_cell_above_the_last_row() {
        let line = json!({ "style": "single", "size": 8, "color": { "rgb": "000000" } });
        let plain = json!({ "type": "tableCell", "content": [] });
        let table = json!({
            "type": "table",
            "formatting": { "styleId": "Bands", "look": row_band_look() },
            "rows": [
                { "cells": [merged_cell("restart"), plain] },
                { "cells": [merged_cell("continue"), plain] }
            ]
        });
        for cleared in ["nil", "none"] {
            let definitions = band_style(
                json!({ "bottom": { "style": "nil" }, "insideH": line }),
                ["band1Horz", "band2Horz"],
                json!({ "bottom": { "style": cleared } }),
            );
            let cells = seeded_cells(&definitions, &table);
            assert_eq!(cells[0][0]["rowspan"], json!(2));
            assert!(
                cells[0][0]["borders"]["bottom"]["size"].is_null(),
                "{cleared}"
            );
        }
    }

    #[test]
    fn a_band_clears_the_right_of_a_cell_short_of_the_grid() {
        let line = json!({ "style": "single", "size": 8, "color": { "rgb": "000000" } });
        let plain = json!({ "type": "tableCell", "content": [] });
        let table = json!({
            "type": "table",
            "formatting": { "styleId": "Bands", "look": row_band_look() },
            "columnWidths": [2000, 2000, 2000],
            "rows": [{ "formatting": { "gridBefore": 1 }, "cells": [plain, plain] }]
        });
        for cleared in ["nil", "none"] {
            let definitions = band_style(
                json!({ "right": line, "insideV": line }),
                ["band1Horz", "band2Horz"],
                json!({ "right": { "style": cleared } }),
            );
            let cells = seeded_cells(&definitions, &table);
            assert!(
                cells[0][1]["borders"]["right"]["size"].is_null(),
                "{cleared}"
            );
        }
    }

    #[test]
    fn a_band_clears_the_sides_of_a_right_to_left_table() {
        let line = json!({ "style": "single", "size": 8, "color": { "rgb": "000000" } });
        let nil = json!({ "style": "nil" });
        let plain = json!({ "type": "tableCell", "content": [] });
        let table = json!({
            "type": "table",
            "formatting": { "styleId": "Bands", "look": row_band_look(), "bidi": true },
            "rows": [{ "cells": [plain, plain] }]
        });
        let definitions = band_style(
            json!({ "left": line, "right": line, "insideV": nil }),
            ["band1Horz", "band2Horz"],
            json!({ "left": nil, "right": nil }),
        );
        let cells = seeded_cells(&definitions, &table);
        assert!(cells[0][1]["borders"]["right"]["size"].is_null());
        assert!(cells[0][0]["borders"]["left"]["size"].is_null());
    }

    #[test]
    fn vertical_band_nil_borders_keep_the_table_sides() {
        let line = json!({ "style": "single", "size": 8, "color": { "rgb": "000000" } });
        let nil = json!({ "style": "nil" });
        let plain = json!({ "type": "tableCell", "content": [] });
        let table = json!({
            "type": "table",
            "formatting": {
                "styleId": "Bands",
                "look": {
                    "firstRow": false, "lastRow": false, "firstColumn": false,
                    "lastColumn": false, "noHBand": true, "noVBand": false
                }
            },
            "rows": [{ "cells": [plain, plain, plain] }]
        });
        let definitions = band_style(
            json!({ "left": line, "right": line, "insideV": line }),
            ["band1Vert", "band2Vert"],
            json!({ "left": nil, "right": nil }),
        );
        let cells = seeded_cells(&definitions, &table);
        let unbanded = seeded_cells(&definitions, &without_bands(&table));
        assert_eq!(cells[0][0]["borders"]["left"]["size"], json!(8));
        assert_eq!(cells[0][2]["borders"]["right"]["size"], json!(8));
        assert!(cells[0][1]["borders"]["left"]["size"].is_null());
        assert_eq!(unbanded[0][1]["borders"]["left"]["size"], json!(8));
        assert_ne!(
            cells[0][1]["borders"]["left"],
            unbanded[0][1]["borders"]["left"]
        );
    }

    fn both_bands_look() -> Value {
        json!({
            "firstRow": false, "lastRow": false, "firstColumn": false, "lastColumn": false,
            "noHBand": false, "noVBand": false
        })
    }

    fn layered_band_style(table_borders: Value, parts: [(&str, Value); 2]) -> Value {
        let parts: Vec<Value> = parts
            .iter()
            .map(|(region, sides)| json!({ "type": region, "tcPr": { "borders": sides } }))
            .collect();
        json!({ "styles": [{
            "type": "table", "styleId": "Bands",
            "tblPr": { "styleRowBandSize": 1, "styleColBandSize": 1, "borders": table_borders },
            "tblStylePr": parts
        }] })
    }

    fn offset_band_table() -> Value {
        let plain = json!({ "type": "tableCell", "content": [] });
        json!({
            "type": "table",
            "formatting": { "styleId": "Bands", "look": both_bands_look() },
            "columnWidths": [2000, 2000, 2000],
            "rows": [
                { "cells": [plain, plain, plain] },
                { "formatting": { "gridBefore": 1 }, "cells": [plain, plain] }
            ]
        })
    }

    fn sized_line(size: u32) -> Value {
        json!({ "style": "single", "size": size, "color": { "rgb": "000000" } })
    }

    #[test]
    fn a_skipped_band_edge_leaves_no_earlier_band_layer_behind() {
        for cleared in ["nil", "none"] {
            let definitions = layered_band_style(
                json!({ "left": sized_line(4) }),
                [
                    ("band2Horz", json!({ "insideV": sized_line(8) })),
                    ("band2Vert", json!({ "left": { "style": cleared } })),
                ],
            );
            let cells = seeded_cells(&definitions, &offset_band_table());
            assert_eq!(
                cells[1][0]["borders"]["left"]["size"],
                json!(4),
                "{cleared}"
            );
        }
    }

    #[test]
    fn a_cleared_vertical_band_edge_shows_the_table_side_over_a_horizontal_band() {
        let plain = json!({ "type": "tableCell", "content": [] });
        let table = json!({
            "type": "table",
            "formatting": { "styleId": "Bands", "look": both_bands_look() },
            "rows": [{ "cells": [plain, plain] }]
        });
        let definitions = layered_band_style(
            json!({ "left": sized_line(4) }),
            [
                ("band1Horz", json!({ "left": sized_line(12) })),
                ("band1Vert", json!({ "left": { "style": "nil" } })),
            ],
        );
        let cells = seeded_cells(&definitions, &table);
        assert_eq!(cells[0][0]["borders"]["left"]["size"], json!(4));
    }

    #[test]
    fn an_empty_grid_takes_its_band_edges_from_the_widest_row() {
        let plain = json!({ "type": "tableCell", "content": [] });
        let missing = json!({
            "type": "table",
            "formatting": {
                "styleId": "Bands",
                "look": {
                    "firstRow": false, "lastRow": false, "firstColumn": false,
                    "lastColumn": false, "noHBand": true, "noVBand": false
                }
            },
            "rows": [{ "cells": [plain, plain] }]
        });
        let mut empty = missing.clone();
        empty["columnWidths"] = json!([]);
        let definitions = band_style(
            json!({ "right": sized_line(12), "insideV": sized_line(4) }),
            ["band1Vert", "band2Vert"],
            json!({ "right": { "style": "nil" } }),
        );
        for (grid, table) in [("empty", empty), ("missing", missing)] {
            let cells = seeded_cells(&definitions, &table);
            assert!(cells[0][0]["borders"]["right"]["size"].is_null(), "{grid}");
            assert_ne!(cells[0][0]["borders"]["right"]["size"], json!(12), "{grid}");
            assert_eq!(cells[0][1]["borders"]["right"]["size"], json!(12), "{grid}");
        }
    }

    fn without_bands(table: &Value) -> Value {
        let mut table = table.clone();
        table["formatting"]["look"]["noHBand"] = json!(true);
        table["formatting"]["look"]["noVBand"] = json!(true);
        table
    }

    #[test]
    fn a_skipped_band_edge_matches_the_same_table_without_bands() {
        let line = sized_line(8);
        let nil = json!({ "style": "nil" });
        let plain = json!({ "type": "tableCell", "content": [] });
        let ruled = json!({ "styles": [{
            "type": "table", "styleId": "Ruled",
            "tblPr": {
                "styleRowBandSize": 1,
                "borders": { "top": line, "bottom": line, "left": line, "right": line }
            },
            "tblStylePr": [
                { "type": "band1Horz", "tcPr": { "borders": { "top": nil, "bottom": nil } } },
                { "type": "firstCol", "tcPr": { "borders": { "bottom": nil } } }
            ]
        }] });
        let ruled_table = json!({
            "type": "table",
            "formatting": {
                "styleId": "Ruled",
                "look": {
                    "firstRow": false, "lastRow": false, "firstColumn": true, "noVBand": true
                }
            },
            "rows": [
                { "cells": [plain, plain, plain] },
                { "cells": [plain, plain, plain] },
                { "cells": [plain, plain, plain] }
            ]
        });
        let merged_table = json!({
            "type": "table",
            "formatting": { "styleId": "Bands", "look": row_band_look() },
            "rows": [
                { "cells": [merged_cell("restart"), plain] },
                { "cells": [merged_cell("continue"), plain] }
            ]
        });
        let offset_table = json!({
            "type": "table",
            "formatting": { "styleId": "Bands", "look": row_band_look() },
            "columnWidths": [2000, 2000, 2000],
            "rows": [{ "formatting": { "gridBefore": 1 }, "cells": [plain, plain] }]
        });
        let constructions = [
            (
                ruled,
                ruled_table,
                vec![
                    (0, 1, "top"),
                    (0, 2, "top"),
                    (2, 1, "bottom"),
                    (2, 2, "bottom"),
                ],
            ),
            (
                band_style(
                    json!({ "bottom": nil, "insideH": line }),
                    ["band1Horz", "band2Horz"],
                    json!({ "bottom": nil }),
                ),
                merged_table,
                vec![(1, 0, "bottom")],
            ),
            (
                band_style(
                    json!({ "left": line, "insideV": line }),
                    ["band1Horz", "band2Horz"],
                    json!({ "insideV": nil }),
                ),
                offset_table,
                vec![(0, 0, "left")],
            ),
            (
                layered_band_style(
                    json!({ "left": sized_line(4) }),
                    [
                        ("band2Horz", json!({ "insideV": sized_line(8) })),
                        ("band2Vert", json!({ "left": nil })),
                    ],
                ),
                offset_band_table(),
                vec![(1, 0, "left")],
            ),
        ];
        for (definitions, table, edges) in constructions {
            let banded = seeded_cells(&definitions, &table);
            let unbanded = seeded_cells(&definitions, &without_bands(&table));
            for (row, column, side) in edges {
                assert_eq!(
                    banded[row][column]["borders"][side], unbanded[row][column]["borders"][side],
                    "{row} {column} {side}"
                );
            }
        }
    }

    #[test]
    fn replayed_drawings_capture_source_properties_and_seed_attributes() {
        let formatting = json!({"hidden": true, "position": 20});
        let run = json!({"type": "run", "formatting": formatting, "content": [
            {"type": "shape", "shape": {"shapeType": "rect", "drawingRunXml": "<w:r><w:drawing/></w:r>"}},
            {"type": "opaqueDrawing", "kind": "drawingRun", "xml": "<w:r><w:drawing/></w:r>"},
            {"type": "drawing", "image": {"wrap": {"type": "inline"}}},
        ]});
        let styles = StyleResolver::new(None);
        let units = run_to_units(&run, None, &styles, &[], &BTreeMap::new());
        assert_eq!(units.len(), 3);
        for (at, unit) in units.iter().enumerate() {
            let UnitContent::Embed { payload, .. } = &unit.content else {
                panic!("expected drawing embed");
            };
            if at < 2 {
                assert_eq!(payload["sourceRun"]["formatting"], formatting);
                assert_eq!(payload["sourceRun"]["attributes"], json!({"hidden": true}));
                assert!(payload["sourceRun"]["propertyChanges"].is_null());
            } else {
                assert!(!payload.contains_key("sourceRun"));
            }
        }
    }

    #[test]
    fn tracked_comment_references_keep_revision_marks() {
        let info = json!({"id": 11, "author": "Ada", "date": "2024-01-01T00:00:00Z"});
        let reference = |id: u32| json!({"type": "run", "formatting": {"bold": true}, "content": [{"type": "commentReference", "id": id}]});
        let tracked = |node_type: &str, id: u32| json!({"type": node_type, "info": info, "content": [reference(id)]});
        let paragraph = json!({"content": [
            tracked("insertion", 3),
            tracked("deletion", 4),
            reference(5),
        ]});
        let styles = StyleResolver::new(None);
        let ParagraphUnits { units, .. } =
            paragraph_units(&paragraph, &styles, None, &BTreeMap::new());
        assert_eq!(units.len(), 3);
        for (unit, id) in units.iter().zip([3, 4, 5]) {
            let UnitContent::Embed { kind, payload } = &unit.content else {
                panic!("expected comment reference embed");
            };
            assert_eq!(kind, "field");
            assert_eq!(payload["modelKind"], json!("commentReference"));
            assert_eq!(payload["commentId"], json!(id));
        }
        let keys = |unit: &InlineUnit| unit.attrs.keys().cloned().collect::<Vec<_>>();
        assert_eq!(keys(&units[0]), ["ins"]);
        assert_eq!(units[0].attrs["ins"]["author"], json!("Ada"));
        assert_eq!(units[0].attrs["ins"]["id"], json!(11));
        assert_eq!(keys(&units[1]), ["del"]);
        assert_eq!(units[1].attrs["del"]["author"], json!("Ada"));
        assert!(keys(&units[2]).is_empty());
    }

    #[test]
    fn tracked_embeds_keep_revision_marks_and_comment_ids() {
        let info = json!({"id": 11, "author": "Ada", "date": "2024-01-01T00:00:00Z"});
        let run = |content: Value| json!({"type": "run", "content": [content]});
        let tracked = |node_type: &str, child: Value| json!({"type": node_type, "info": info, "content": [child]});
        let opaque = || json!({"type": "opaqueDrawing", "kind": "object", "xml": "<w:object/>"});
        let paragraph = json!({"content": [
            tracked("insertion", run(json!({"type": "drawing", "image": {"wrap": {"type": "inline"}}}))),
            tracked("insertion", run(json!({"type": "shape", "shape": {"shapeType": "rect"}}))),
            tracked("insertion", run(json!({"type": "chart", "chart": {"chartType": "bar"}}))),
            tracked("insertion", run(opaque())),
            tracked("deletion", run(opaque())),
            {"type": "commentRangeStart", "id": 3},
            run(opaque()),
            {"type": "commentRangeEnd", "id": 3},
        ]});
        let styles = StyleResolver::new(None);
        let ParagraphUnits {
            units,
            comment_marks,
            ..
        } = paragraph_units(&paragraph, &styles, None, &BTreeMap::new());
        assert_eq!(units.len(), 6);
        for (unit, kind) in
            units[..5]
                .iter()
                .zip(["image", "shape", "chart", "opaqueDrawing", "opaqueDrawing"])
        {
            let UnitContent::Embed { kind: actual, .. } = &unit.content else {
                panic!("expected embed unit");
            };
            assert_eq!(actual, kind);
        }
        for unit in &units[..4] {
            assert_eq!(unit.attrs["ins"]["author"], json!("Ada"));
        }
        assert_eq!(units[4].attrs["del"]["author"], json!("Ada"));
        assert_eq!(
            comment_marks,
            [
                CommentMark {
                    unit: 5,
                    start: true,
                    id: "3".to_owned()
                },
                CommentMark {
                    unit: 6,
                    start: false,
                    id: "3".to_owned()
                }
            ]
        );
    }

    #[test]
    fn hyperlinks_keep_embeds_and_comment_ids() {
        let run = |content: Value| json!({"type": "run", "content": [content]});
        let link = |child: Value| json!({"type": "hyperlink", "href": "https://example.com", "children": [child]});
        let paragraph = json!({"content": [
            {"type": "commentRangeStart", "id": 5},
            link(run(json!({"type": "drawing", "image": {"wrap": {"type": "inline"}}}))),
            link(run(json!({"type": "opaqueDrawing", "kind": "object", "xml": "<w:object/>"}))),
            {"type": "commentRangeEnd", "id": 5},
        ]});
        let styles = StyleResolver::new(None);
        let ParagraphUnits {
            units,
            comment_marks,
            ..
        } = paragraph_units(&paragraph, &styles, None, &BTreeMap::new());
        assert_eq!(units.len(), 2);
        assert_eq!(
            comment_marks,
            [
                CommentMark {
                    unit: 0,
                    start: true,
                    id: "5".to_owned()
                },
                CommentMark {
                    unit: 2,
                    start: false,
                    id: "5".to_owned()
                }
            ]
        );
        for unit in &units {
            let UnitContent::Embed { kind, .. } = &unit.content else {
                panic!("expected embed unit");
            };
            assert!(kind == "image" || kind == "opaqueDrawing");
            assert_eq!(
                unit.attrs["hyperlink"]["href"],
                json!("https://example.com")
            );
        }
    }

    #[test]
    fn comprehensive_native_layout_accepts_authored_page_number_start() {
        let bytes = include_bytes!(
            "../../betteroffice-docx/tests/corpus/fixtures/wordprocessingml-comprehensive.docx"
        );
        let parsed =
            docx_parse::parse_docx_s9_wire(bytes, docx_parse::S9ParseOptions::default()).unwrap();
        let package = parsed.document.package;
        let mut sections: Vec<Value> = package
            .document
            .sections
            .unwrap()
            .into_iter()
            .map(|section| json!({"properties":section.properties}))
            .collect();
        assert!(
            sections.iter().any(
                |section| section["properties"]["pageNumbering"]["start"].as_f64() == Some(1.0)
            )
        );
        sections.push(json!({"properties":package.document.final_section_properties}));
        let request = json!({"bodyStory":"body", "options":{"pageGap":24}, "regions":{"sections":sections, "settings":package.settings}, "renderEnv":{}}).to_string();
        let engine = crate::EngineSession::new(74003);
        seed_from_docx(engine.doc(), bytes).unwrap();
        engine.layout_font_requirements_json(&request).unwrap();
        let layout: Value =
            serde_json::from_str(&engine.layout_document_with_regions_json(&request).unwrap())
                .unwrap();
        assert!(!layout["layout"]["pages"].as_array().unwrap().is_empty());
    }

    #[test]
    fn raw_blocks_seed_no_content_control_or_child_story() {
        let mut context = LoweringContext {
            package_depth: 0,
            styles: StyleResolver::new(None),
            theme: None,
            source_json: Arc::new(BTreeMap::new()),
            plans: Vec::new(),
            compatibility_mode: 12,
            root: "body".to_owned(),
            paragraphs: Vec::new(),
            opaque_sequences: Vec::new(),
            source: SourceStructure::default(),
            provenance: Provenance::default(),
            locators: HashMap::new(),
        };
        visit_story(
            &mut context,
            "body".to_owned(),
            &[
                json!({"type":"paragraph","content":[]}),
                json!({"type":"rawXml","xml":"<x:block/>"}),
                json!({"type":"paragraph","content":[]}),
            ],
            StoryOptions {
                include_page_breaks: true,
                append_body_tail: true,
                seed_comments: true,
            },
        );
        assert_eq!(context.plans.len(), 1);
        assert_eq!(context.plans[0].units.len(), 2);
        assert!(context.plans[0].units.iter().all(
            |unit| matches!(&unit.content, UnitContent::Embed { kind, .. } if kind == "pilcrow")
        ));
    }

    #[test]
    fn raw_inline_nodes_leave_run_boundaries_intact() {
        let properties = paragraph_units(
            &json!({"content":[
                {"type":"run","content":[{"type":"text","text":"A"}]},
                {"type":"rawXml","xml":"<x:mark/>"},
                {"type":"run","content":[{"type":"text","text":"B"}]}
            ]}),
            &StyleResolver::new(None),
            None,
            &BTreeMap::new(),
        )
        .ppr;
        assert_eq!(
            properties["_originalRunBoundaries"]
                .as_array()
                .unwrap()
                .len(),
            2
        );
    }

    #[test]
    fn a_kept_word_element_holding_content_is_one_unit_of_the_recorded_run_boundaries() {
        let recorded = |raw: &str| {
            let properties = paragraph_units(
                &json!({"content":[
                    {"type":"run","content":[{"type":"text","text":"Head "}]},
                    {"type":"rawXml","xml":raw},
                    {"type":"run","content":[{"type":"text","text":" Mid"}]},
                    {"type":"run","content":[{"type":"break","breakType":"page"}]},
                    {"type":"run","content":[{"type":"text","text":"End"}]}
                ]}),
                &StyleResolver::new(None),
                None,
                &BTreeMap::new(),
            )
            .ppr;
            let boundaries = properties["_originalRunBoundaries"].as_array().unwrap();
            let texts: Vec<_> = boundaries
                .iter()
                .map(|boundary| boundary["text"].as_str().unwrap().to_owned())
                .collect();
            let breaks: Vec<_> = boundaries
                .iter()
                .map(|boundary| boundary.get("breaks").cloned())
                .collect();
            (texts, breaks)
        };
        let page = Some(json!([{"offset": 0, "type": "page"}]));
        let (texts, breaks) = recorded("<w:zzz><w:r><w:t>inner</w:t></w:r></w:zzz>");
        assert_eq!(texts, ["Head ", "\u{fffc}", " Mid", "", "End"]);
        assert_eq!(breaks, [None, None, None, page.clone(), None]);
        for zero_units in [r#"<w:subDoc r:id="rId9"/>"#, r#"<x:foo xmlns:x="urn:x"/>"#] {
            let (texts, breaks) = recorded(zero_units);
            assert_eq!(texts, ["Head ", " Mid", "", "End"], "{zero_units}");
            assert_eq!(breaks, [None, None, page.clone(), None], "{zero_units}");
        }
    }

    #[test]
    fn numbering_indents_precede_styles_and_ignore_zero_first_line() {
        let style_data = json!({"styles":[{"styleId":"List","type":"paragraph","pPr":{"indentLeft":720,"indentFirstLine":180,"hangingIndent":false}}]});
        for styles in [
            StyleResolver::new(Some(&style_data)),
            StyleResolver::new(None),
        ] {
            for direct in [
                json!({}),
                json!({"indentFirstLine":0}),
                json!({"indentFirstLine":0,"hangingIndent":true}),
            ] {
                let mut formatting = direct;
                formatting["styleId"] = json!("List");
                let properties = paragraph_attrs(
                    &json!({"formatting":formatting,"listRendering":{"indentLeft":1440,"indentFirstLine":-360,"hangingIndent":true},"content":[]}),
                    &styles,
                    &[],
                    &[],
                    None,
                );
                assert_eq!(properties["indentLeft"], json!(1440));
                assert_eq!(properties["indentFirstLine"], json!(-360));
                assert_eq!(properties["hangingIndent"], json!(true));
            }
            let properties = paragraph_attrs(
                &json!({"formatting":{"styleId":"List","indentLeft":0,"indentFirstLine":240,"hangingIndent":false},"listRendering":{"indentLeft":1440,"indentFirstLine":-360,"hangingIndent":true},"content":[]}),
                &styles,
                &[],
                &[],
                None,
            );
            assert_eq!(properties["indentLeft"], json!(0));
            assert_eq!(properties["indentFirstLine"], json!(240));
            assert_eq!(properties["hangingIndent"], json!(false));
        }
    }

    #[test]
    fn first_line_value_and_kind_share_one_source() {
        let hanging_styles = StyleResolver::new(Some(
            &json!({"styles":[{"styleId":"Normal","type":"paragraph","default":true,"pPr":{"indentLeft":1450,"indentFirstLine":-730,"hangingIndent":true}}]}),
        ));
        let first_styles = StyleResolver::new(Some(
            &json!({"styles":[{"styleId":"Normal","type":"paragraph","default":true,"pPr":{"indentLeft":1450,"indentFirstLine":720}}]}),
        ));
        let properties = paragraph_attrs(
            &json!({"formatting":{"indentLeft":2160,"indentFirstLine":720},"content":[]}),
            &hanging_styles,
            &[],
            &[],
            None,
        );
        assert_eq!(properties["indentLeft"], json!(2160));
        assert_eq!(properties["indentFirstLine"], json!(720));
        assert_eq!(properties["hangingIndent"], json!(false));
        let properties = paragraph_attrs(
            &json!({"formatting":{"indentLeft":720,"indentFirstLine":0},"content":[]}),
            &hanging_styles,
            &[],
            &[],
            None,
        );
        assert_eq!(properties["indentFirstLine"], json!(0));
        assert_eq!(properties["hangingIndent"], json!(false));
        let properties = paragraph_attrs(
            &json!({"formatting":{"indentLeft":1425},"content":[]}),
            &hanging_styles,
            &[],
            &[],
            None,
        );
        assert_eq!(properties["indentLeft"], json!(1425));
        assert_eq!(properties["indentFirstLine"], json!(-730));
        assert_eq!(properties["hangingIndent"], json!(true));
        let properties = paragraph_attrs(
            &json!({"formatting":{"indentLeft":2160,"indentFirstLine":-720,"hangingIndent":true},"content":[]}),
            &first_styles,
            &[],
            &[],
            None,
        );
        assert_eq!(properties["indentFirstLine"], json!(-720));
        assert_eq!(properties["hangingIndent"], json!(true));
        let properties = paragraph_attrs(
            &json!({"formatting":{"indentFirstLine":720},"listRendering":{"indentLeft":1440,"indentFirstLine":-360,"hangingIndent":true},"content":[]}),
            &hanging_styles,
            &[],
            &[],
            None,
        );
        assert_eq!(properties["indentFirstLine"], json!(720));
        assert_eq!(properties["hangingIndent"], json!(false));
        let properties = paragraph_attrs(
            &json!({"formatting":{},"listRendering":{"indentLeft":1440,"indentFirstLine":300},"content":[]}),
            &hanging_styles,
            &[],
            &[],
            None,
        );
        assert_eq!(properties["indentFirstLine"], json!(300));
        assert_eq!(properties["hangingIndent"], json!(false));
        let properties = paragraph_attrs(
            &json!({"formatting":{"indentFirstLine":0},"listRendering":{"indentLeft":1440,"indentFirstLine":-360,"hangingIndent":true},"content":[]}),
            &hanging_styles,
            &[],
            &[],
            None,
        );
        assert_eq!(properties["indentFirstLine"], json!(-360));
        assert_eq!(properties["hangingIndent"], json!(true));
        let properties = paragraph_attrs(
            &json!({"formatting":{"indentFirstLine":-720,"hangingIndent":true},"listRendering":{"indentLeft":2145},"content":[]}),
            &hanging_styles,
            &[],
            &[],
            None,
        );
        assert_eq!(properties["indentLeft"], json!(2145));
        assert_eq!(properties["indentFirstLine"], json!(-720));
        assert_eq!(properties["hangingIndent"], json!(true));
    }

    #[test]
    fn derived_first_line_without_flag_clears_base_hanging() {
        let styles = StyleResolver::new(Some(
            &json!({"docDefaults":{"pPr":{"indentFirstLine":-730,"hangingIndent":true}},"styles":[{"styleId":"Derived","type":"paragraph","pPr":{"indentFirstLine":200}}]}),
        ));
        let properties = paragraph_attrs(
            &json!({"formatting":{"styleId":"Derived"},"content":[]}),
            &styles,
            &[],
            &[],
            None,
        );
        assert_eq!(properties["indentFirstLine"], json!(200));
        assert_eq!(properties["hangingIndent"], json!(false));
        let styles = StyleResolver::new(Some(
            &json!({"docDefaults":{"pPr":{"indentFirstLine":-730,"hangingIndent":true}},"styles":[{"styleId":"Derived","type":"paragraph","pPr":{"indentFirstLine":0}}]}),
        ));
        let properties = paragraph_attrs(
            &json!({"formatting":{"styleId":"Derived"},"content":[]}),
            &styles,
            &[],
            &[],
            None,
        );
        assert_eq!(properties["indentFirstLine"], json!(0));
        assert_eq!(properties["hangingIndent"], json!(false));
        let styles = StyleResolver::new(Some(
            &json!({"docDefaults":{"pPr":{"indentFirstLine":200}},"styles":[{"styleId":"Derived","type":"paragraph","pPr":{"indentFirstLine":-360,"hangingIndent":true}}]}),
        ));
        let properties = paragraph_attrs(
            &json!({"formatting":{"styleId":"Derived"},"content":[]}),
            &styles,
            &[],
            &[],
            None,
        );
        assert_eq!(properties["indentFirstLine"], json!(-360));
        assert_eq!(properties["hangingIndent"], json!(true));
    }

    #[test]
    fn indent_kind_pairs_merge_atomically_including_zero() {
        let base = json!({"indentFirstLine":-730,"hangingIndent":true});
        let derived = json!({"indentFirstLine":200});
        let merged = merge_paragraph_formatting(Some(&base), Some(&derived)).unwrap();
        assert_eq!(merged["indentFirstLine"], json!(200));
        assert!(merged.get("hangingIndent").is_none());
        let derived = json!({"indentFirstLine":0});
        let merged = merge_paragraph_formatting(Some(&base), Some(&derived)).unwrap();
        assert_eq!(merged["indentFirstLine"], json!(0));
        assert!(merged.get("hangingIndent").is_none());
        let base = json!({"indentFirstLine":200});
        let derived = json!({"hangingIndent":true});
        let merged = merge_paragraph_formatting(Some(&base), Some(&derived)).unwrap();
        assert_eq!(merged["indentFirstLine"], json!(200));
        assert!(merged.get("hangingIndent").is_none());
        let base = json!({"indentFirstLine":-730,"hangingIndent":true});
        let derived = json!({"indentLeft":720});
        let merged = merge_paragraph_formatting(Some(&base), Some(&derived)).unwrap();
        assert_eq!(merged["indentFirstLine"], json!(-730));
        assert_eq!(merged["hangingIndent"], json!(true));
    }

    #[test]
    fn parsed_indent_xml_seeds_matching_attrs() {
        fn ppr(xml: &str) -> Value {
            let limits = docx_parse::xml::ParseLimits::default();
            let mut budget = docx_parse::xml::ParseBudget::new(&limits);
            let root = docx_parse::xml::parse_xml(xml.as_bytes(), "formatting.xml", &mut budget)
                .unwrap()
                .root()
                .unwrap()
                .clone();
            serde_json::to_string(
                &docx_parse::parse_paragraph_properties(Some(&root), None).unwrap(),
            )
            .ok()
            .and_then(|s| serde_json::from_str::<serde_json::Value>(&s).ok())
            .unwrap()
        }
        let style_ppr = ppr(r#"<w:pPr><w:ind w:left="1450" w:hanging="730"/></w:pPr>"#);
        assert_eq!(style_ppr["indentFirstLine"], json!(-730.0));
        assert_eq!(style_ppr["hangingIndent"], json!(true));
        let direct_ppr = ppr(r#"<w:pPr><w:ind w:left="2160" w:firstLine="720"/></w:pPr>"#);
        assert_eq!(direct_ppr["indentFirstLine"], json!(720.0));
        assert!(direct_ppr.get("hangingIndent").is_none());
        let styles = StyleResolver::new(Some(
            &json!({"styles":[{"styleId":"Normal","type":"paragraph","default":true,"pPr":style_ppr}]}),
        ));
        let properties = paragraph_attrs(
            &json!({"formatting": direct_ppr, "content": []}),
            &styles,
            &[],
            &[],
            None,
        );
        assert_eq!(properties["indentLeft"], json!(2160.0));
        assert_eq!(properties["indentFirstLine"], json!(720.0));
        assert_eq!(properties["hangingIndent"], json!(false));
    }

    #[test]
    fn direct_num_id_zero_cancels_paragraph_style_indents() {
        let num_zero = r#"<w:numPr><w:numId w:val="0"/></w:numPr>"#;
        let num_one = r#"<w:numPr><w:numId w:val="1"/></w:numPr>"#;
        let hanging = r#"<w:ind w:left="720" w:hanging="360"/>"#;
        let styles = format!(
            r#"<w:styles {}>
                <w:style w:type="paragraph" w:styleId="Plain"><w:pPr><w:ind w:left="720"/></w:pPr></w:style>
                <w:style w:type="paragraph" w:styleId="List"><w:pPr>{num_one}<w:ind w:left="720" w:firstLine="360"/></w:pPr></w:style>
                <w:style w:type="paragraph" w:styleId="Hanging"><w:pPr>{hanging}</w:pPr></w:style>
                <w:style w:type="paragraph" w:styleId="Right"><w:pPr><w:ind w:left="720" w:right="360"/></w:pPr></w:style>
                <w:style w:type="paragraph" w:styleId="Start"><w:pPr><w:ind w:start="720"/></w:pPr></w:style>
                <w:style w:type="paragraph" w:styleId="Derived"><w:basedOn w:val="Start"/></w:style>
                <w:style w:type="paragraph" w:styleId="StyleZero"><w:pPr>{num_zero}{hanging}</w:pPr></w:style>
                <w:style w:type="table" w:styleId="Cells"><w:pPr><w:ind w:left="540" w:hanging="180"/></w:pPr></w:style>
            </w:styles>"#,
            fixture::namespaces()
        );
        let numbering = format!(
            r#"<w:numbering {}><w:abstractNum w:abstractNumId="0"><w:lvl w:ilvl="0"><w:start w:val="1"/><w:numFmt w:val="decimal"/><w:lvlText w:val="%1."/><w:pPr><w:ind w:left="900" w:hanging="180"/></w:pPr></w:lvl></w:abstractNum><w:num w:numId="1"><w:abstractNumId w:val="0"/></w:num></w:numbering>"#,
            fixture::namespaces()
        );
        let revision = format!(
            r#"<w:pPrChange w:id="1" w:author="Author"><w:pPr>{num_zero}</w:pPr></w:pPrChange>"#
        );
        let cases = [
            ("Plain", num_zero, "", [0.0, 0.0, 0.0, 0.0]),
            ("List", num_zero, "", [0.0, 0.0, 0.0, 0.0]),
            ("Hanging", num_zero, "", [0.0, 0.0, 0.0, 0.0]),
            ("Right", num_zero, "", [0.0, 24.0, 0.0, 0.0]),
            (
                "Plain",
                num_zero,
                r#"<w:ind w:firstLine="180"/>"#,
                [0.0, 0.0, 12.0, 0.0],
            ),
            (
                "Derived",
                num_zero,
                "<w:mirrorIndents/>",
                [0.0, 0.0, 0.0, 0.0],
            ),
            ("StyleZero", "", "", [48.0, 0.0, 0.0, 24.0]),
            ("StyleZero", num_zero, "", [0.0, 0.0, 0.0, 0.0]),
            ("Plain", "", "", [48.0, 0.0, 0.0, 0.0]),
            (
                "Plain",
                num_zero,
                r#"<w:ind w:left="360"/>"#,
                [24.0, 0.0, 0.0, 0.0],
            ),
            (
                "Hanging",
                num_zero,
                r#"<w:ind w:hanging="180"/>"#,
                [0.0, 0.0, 0.0, 12.0],
            ),
            (
                "Plain",
                num_zero,
                r#"<w:ind w:start="360"/>"#,
                [24.0, 0.0, 0.0, 0.0],
            ),
            ("Plain", num_one, "", [60.0, 0.0, 0.0, 12.0]),
            ("Hanging", "", revision.as_str(), [48.0, 0.0, 0.0, 24.0]),
        ];
        let body: String = cases
            .iter()
            .enumerate()
            .map(|(index, (style, numbering, direct, _))| {
                fixture::para(
                    &format!("{:08X}", index + 1),
                    &format!(
                        r#"<w:pPr><w:pStyle w:val="{style}"/>{numbering}{direct}</w:pPr>{}"#,
                        fixture::run("Text")
                    ),
                )
            })
            .collect();
        let cell = fixture::para(
            "10000001",
            &format!(
                r#"<w:pPr><w:pStyle w:val="Plain"/>{num_zero}</w:pPr>{}"#,
                fixture::run("Cell")
            ),
        );
        let table_only = fixture::para(
            "10000002",
            &format!("<w:pPr>{num_zero}</w:pPr>{}", fixture::run("Table only")),
        );
        let body = format!(
            r#"{body}<w:tbl><w:tblPr><w:tblStyle w:val="Cells"/></w:tblPr><w:tblGrid><w:gridCol w:w="2000"/></w:tblGrid><w:tr><w:tc>{cell}{table_only}</w:tc></w:tr></w:tbl>"#
        );
        let bytes = fixture::Package::new(&body)
            .styles(&styles)
            .numbering(&numbering)
            .bytes();
        let doc = EditingDoc::new(1);
        seed_from_docx(&doc, &bytes).unwrap();
        let indents = |block: &docx_layout::types::LayoutBlock| {
            let docx_layout::types::LayoutBlock::Paragraph(paragraph) = block else {
                panic!("expected paragraph");
            };
            paragraph
                .attrs
                .as_ref()
                .and_then(|attrs| attrs.indent.as_ref())
                .map_or([0.0; 4], |indent| {
                    [indent.left, indent.right, indent.first_line, indent.hanging]
                        .map(|value| value.unwrap_or_default())
                })
        };
        let blocks =
            crate::bridge::yrs_doc_to_layout_blocks(&doc, "body", &Default::default()).unwrap();
        for (index, (style, numbering, direct, expected)) in cases.into_iter().enumerate() {
            assert_eq!(
                indents(&blocks[index]),
                expected,
                "{style} {numbering} {direct}"
            );
        }
        let blocks =
            crate::bridge::yrs_doc_to_layout_blocks(&doc, "body:t0:r0c0", &Default::default())
                .unwrap();
        assert_eq!(indents(&blocks[0]), [0.0, 0.0, 0.0, 12.0]);
        assert_eq!(indents(&blocks[1]), [36.0, 0.0, 0.0, 12.0]);
    }

    #[test]
    fn direct_num_id_zero_ignores_a_table_style_named_as_paragraph_style() {
        let styles = StyleResolver::new(Some(&json!({
            "styles": [
                {"styleId": "Normal", "type": "paragraph", "default": true},
                {"styleId": "Cells", "type": "table", "pPr": {"indentLeft": 540}}
            ]
        })));
        let named = |style: &str, num_zero: bool| {
            let formatting = if num_zero {
                json!({"styleId": style, "numPr": {"numId": 0}})
            } else {
                json!({"styleId": style})
            };
            paragraph_attrs(
                &json!({"formatting": formatting, "content": []}),
                &styles,
                &[],
                &[],
                None,
            )
        };
        assert_eq!(
            named("Cells", true)["indentLeft"],
            named("Cells", false)["indentLeft"]
        );
    }

    #[test]
    fn direct_num_id_zero_preserves_explicit_style_zero_over_doc_defaults() {
        let styles = StyleResolver::new(Some(&json!({
            "docDefaults": {"pPr": {"indentLeft": 720, "indentFirstLine": -180, "hangingIndent": true}},
            "styles": [{"styleId": "Normal", "type": "paragraph", "default": true, "pPr": {"indentLeft": 0}}]
        })));
        let attrs = paragraph_attrs(
            &json!({"formatting": {"styleId": "Normal", "numPr": {"numId": 0}}, "content": []}),
            &styles,
            &[],
            &[],
            None,
        );
        assert_eq!(attrs["indentLeft"], json!(0));
        assert_eq!(attrs["indentFirstLine"], json!(-180));
        assert_eq!(attrs["hangingIndent"], json!(true));
    }

    #[test]
    fn direct_num_id_zero_clears_style_first_line_pair_over_table_and_defaults() {
        let mut styles = StyleResolver::new(Some(&json!({
            "docDefaults": {"pPr": {"indentFirstLine": -360, "hangingIndent": true}},
            "styles": [{"styleId": "Normal", "type": "paragraph", "default": true,
                "pPr": {"indentLeft": 720, "indentFirstLine": 360, "hangingIndent": false}}]
        })));
        styles.set_table_paragraph_formatting(Some(json!({"indentFirstLine": 240})));
        let attrs = paragraph_attrs(
            &json!({"formatting": {"styleId": "Normal", "numPr": {"numId": 0}}, "content": []}),
            &styles,
            &[],
            &[],
            None,
        );
        assert_eq!(attrs["indentLeft"], json!(0));
        assert_eq!(attrs["indentFirstLine"], json!(0));
        assert_eq!(attrs["hangingIndent"], json!(false));
    }

    #[test]
    fn numbering_level_marker_format_preserves_explicit_off() {
        let styles = StyleResolver::new(None);
        let properties = paragraph_attrs(
            &json!({"formatting":{},"listRendering":{"marker":"1.","numFmt":"decimal","markerBold":false,"markerItalic":false,"markerColor":{"rgb":"000000"},"markerFontFamily":"Times New Roman","markerFontSize":12.0},"content":[]}),
            &styles,
            &[],
            &[],
            None,
        );
        assert_eq!(properties["listMarker"], json!("1."));
        assert_eq!(properties["listMarkerBold"], json!(false));
        assert_eq!(properties["listMarkerItalic"], json!(false));
        assert_eq!(properties["listMarkerColor"], json!({"rgb":"000000"}));
        assert_eq!(properties["listMarkerFontFamily"], json!("Times New Roman"));
        assert_eq!(properties["listMarkerFontSize"], json!(12.0));
    }

    #[test]
    fn paragraph_and_run_formatting_preserve_uncached_resolution() {
        let definitions = json!({
            "docDefaults": { "pPr": { "alignment": "left" }, "rPr": { "bold": false } },
            "styles": [
                { "styleId": "Normal", "type": "paragraph", "default": true,
                    "pPr": { "spaceAfter": 120 }, "rPr": { "bold": true } },
                { "styleId": "Body", "type": "paragraph", "rPr": { "italic": true } },
                { "styleId": "body", "type": "paragraph", "rPr": { "italic": false } },
                { "styleId": "Character", "type": "character", "default": true,
                    "rPr": { "fontFamily": { "asciiTheme": "minorHAnsi" } } },
                { "styleId": "Accent", "type": "character",
                    "rPr": { "fontFamily": { "ascii": "Example" }, "bold": false } }
            ]
        });
        let extras = [
            Value::Null,
            json!(false),
            json!(5),
            json!("extra"),
            json!([null, {}]),
            json!({}),
            json!({ "bold": false, "fontFamily": { "ascii": "Direct" } }),
        ];
        let assert_formatting = |styles: &StyleResolver, style_id: Option<&str>| {
            let paragraph = json!({ "formatting": { "styleId": style_id }, "content": [] });
            let (ppr, run) = styles.resolve_paragraph_style_uncached(style_id);
            let inherited_run = styles.enabled.then_some(run.as_ref()).flatten();
            for extra in std::iter::once(None).chain(extras.iter().map(Some)) {
                let actual = paragraph_style_formatting(&paragraph, styles, extra);
                let expected = merge_text_formatting(inherited_run, extra);
                assert_eq!(actual.as_deref(), expected.as_ref());
            }
            let attrs = paragraph_attrs(&paragraph, styles, &[], &[], None);
            if styles.enabled {
                for key in STYLE_FALLBACK_KEYS {
                    assert_eq!(
                        attrs.get(key),
                        Some(field(ppr.as_ref(), key).unwrap_or(&Value::Null))
                    );
                }
                let character = styles
                    .default_style("character")
                    .and_then(|style| field(Some(style), "rPr"));
                let expected = merge_text_formatting(run.as_ref(), character);
                assert_eq!(
                    attrs.get("defaultTextFormatting"),
                    Some(expected.as_ref().unwrap_or(&Value::Null))
                );
            }
            let formatting = json!({ "styleId": style_id, "color": { "rgb": "123456" } });
            let run = style_id.and_then(|id| styles.resolve_run_style_uncached(Some(id)));
            assert_eq!(
                resolved_text_formatting(Some(&formatting), styles),
                merge_text_formatting(run.as_ref(), Some(&formatting))
            );
            assert_eq!(
                styles.resolve_run_style(style_id).as_deref(),
                styles.resolve_run_style_uncached(style_id).as_ref()
            );
            let memo = styles.memo.state.lock().unwrap();
            assert!(memo.bytes <= STYLE_MEMO_BYTES);
            assert!(memo.paragraphs.styles.len() <= styles.styles.len());
            assert!(memo.runs.styles.len() <= styles.styles.len());
        };
        for styles in [
            StyleResolver::new(Some(&definitions)),
            StyleResolver::new(Some(&json!({}))),
            StyleResolver::new(None),
        ] {
            for _ in 0..2 {
                for style_id in [
                    None,
                    Some(""),
                    Some("Missing"),
                    Some("Normal"),
                    Some("Body"),
                    Some("body"),
                    Some("Character"),
                    Some("Accent"),
                ] {
                    assert_formatting(&styles, style_id);
                }
            }
        }
        let styles = StyleResolver::new(Some(&json!({})));
        let absent = styles.resolve_paragraph_style(None);
        let undefined = styles.resolve_paragraph_style(Some("Missing"));
        assert_eq!(
            absent.paragraph,
            Some(json!({ "spaceAfter": 160, "lineSpacing": 259, "lineSpacingRule": "auto" }))
        );
        assert_eq!(undefined.paragraph, None);
        assert!(!Arc::ptr_eq(&absent, &undefined));
        assert!(Arc::ptr_eq(
            &undefined,
            &styles.resolve_paragraph_style(Some("AnotherMissing"))
        ));

        let font_name = "x".repeat(64 << 10);
        let mut definitions = json!({
            "docDefaults": {
                "pPr": { "alignment": "left", "runProperties": { "fontFamily": { "ascii": font_name } } },
                "rPr": { "bold": false, "fontFamily": { "ascii": font_name } }
            },
            "styles": [
                { "styleId": "Character", "type": "character", "default": true,
                    "rPr": { "italic": true } }
            ]
        });
        definitions["styles"]
            .as_array_mut()
            .unwrap()
            .extend((0..200).map(|index| {
                json!({
                    "styleId": format!("Defined{index}"), "type": "paragraph",
                    "pPr": { "spaceAfter": index }, "rPr": { "bold": index % 2 == 0 }
                })
            }));
        let mut styles = StyleResolver::new(Some(&definitions));
        let mut style_ids = Vec::new();
        for index in 0..500 {
            style_ids.push(format!("Undefined{index}"));
            if index < 200 {
                style_ids.push(format!("Defined{index}"));
            }
        }
        assert_formatting(&styles, None);
        assert!(Arc::ptr_eq(
            &styles.resolve_run_style(None).unwrap(),
            &styles.resolve_run_style(Some("Undefined0")).unwrap()
        ));
        for _ in 0..2 {
            for style_id in &style_ids {
                assert_formatting(&styles, Some(style_id));
            }
        }
        {
            let memo = styles.memo.state.lock().unwrap();
            assert!(memo.bytes > STYLE_MEMO_BYTES / 2);
            assert!(memo.paragraphs.absent.is_some());
            assert!(memo.paragraphs.undefined.is_some());
            assert!(memo.runs.unstyled.is_some());
            assert!(memo.paragraphs.styles.len() < 200);
            assert!(memo.runs.styles.len() < 200);
        }
        let cloned = styles.clone();
        assert_eq!(cloned.memo.state.lock().unwrap().bytes, 0);
        let previous = styles.set_table_paragraph_formatting(Some(json!({ "alignment": "right" })));
        assert_eq!(previous, None);
        assert_eq!(styles.memo.state.lock().unwrap().bytes, 0);
        assert_formatting(&styles, Some("Defined0"));
        let outer = styles.set_table_paragraph_formatting(Some(json!({ "alignment": "center" })));
        assert_eq!(outer, Some(json!({ "alignment": "right" })));
        assert_eq!(styles.memo.state.lock().unwrap().bytes, 0);
        assert_formatting(&styles, Some("Defined0"));
        styles.restore_table_paragraph_formatting(outer);
        assert_eq!(styles.memo.state.lock().unwrap().bytes, 0);
        assert_formatting(&styles, Some("Defined0"));
        styles.restore_table_paragraph_formatting(previous);
        assert_eq!(styles.memo.state.lock().unwrap().bytes, 0);
        assert_formatting(&styles, Some("Defined0"));
    }

    #[test]
    fn style_memo_bounds_empty_styles_with_long_ids() {
        let ids = (0..5000)
            .map(|index| format!("{index:0>1024}"))
            .collect::<Vec<_>>();
        let definitions = json!({
            "styles": ids
                .iter()
                .map(|id| json!({ "styleId": id, "type": "paragraph" }))
                .collect::<Vec<_>>()
        });
        let styles = StyleResolver::new(Some(&definitions));
        for id in &ids {
            let resolved = styles.resolve_paragraph_style(Some(id));
            let (paragraph, run) = styles.resolve_paragraph_style_uncached(Some(id));
            assert_eq!(resolved.paragraph, paragraph);
            assert_eq!(resolved.run.as_deref(), run.as_ref());
            assert_eq!(
                styles.resolve_run_style(Some(id)).as_deref(),
                styles.resolve_run_style_uncached(Some(id)).as_ref()
            );
        }
        let memo = styles.memo.state.lock().unwrap();
        assert!(memo.bytes <= STYLE_MEMO_BYTES);
        assert!(memo.paragraphs.styles.len() + memo.runs.styles.len() < ids.len());
    }

    #[test]
    fn owned_text_formatting_matches_reference_merging() {
        fn reference(target: Option<&Value>, source: Option<&Value>) -> Option<Value> {
            let Some(source_object) = object(source) else {
                return target.cloned();
            };
            let Some(target_object) = object(target) else {
                return source.cloned();
            };
            let mut result = target_object.clone();
            for (key, value) in source_object {
                if key == "fontFamily" && value.is_object() {
                    result.insert(
                        key.clone(),
                        merge_font_family(target_object.get(key), value),
                    );
                } else if key == "color" && value.is_object() {
                    let explicit = ["rgb", "themeColor", "themeTint", "themeShade"]
                        .iter()
                        .any(|key| truthy(field(Some(value), key)));
                    if !truthy(field(Some(value), "auto")) || explicit {
                        result.insert(key.clone(), value.clone());
                    }
                } else if value.is_object() {
                    result.insert(
                        key.clone(),
                        merge_plain(target_object.get(key), Some(value)).unwrap(),
                    );
                } else {
                    result.insert(key.clone(), value.clone());
                }
            }
            Some(Value::Object(result))
        }
        let values = [
            Value::Null,
            json!(false),
            json!(5),
            json!("formatting"),
            json!([null, {}]),
            json!({}),
            json!({ "bold": true, "italic": false, "fontSize": 22.0 }),
            json!({ "fontSize": -0.0, "spacing": 0.0 }),
            json!({ "fontSize": 0.0, "spacing": -0.0 }),
            json!({ "fontFamily": { "ascii": "Explicit", "hAnsiTheme": "minorHAnsi", "cs": "Complex", "extra": null } }),
            json!({ "fontFamily": { "asciiTheme": "majorHAnsi", "hAnsi": "Direct", "csTheme": "minorBidi", "extra": false } }),
            json!({ "fontFamily": null, "color": { "rgb": "123456" }, "underline": { "style": "single", "color": null } }),
            json!({ "color": { "auto": true }, "underline": { "style": "none" } }),
            json!({ "color": { "auto": true, "themeColor": "accent1" }, "underline": { "color": { "rgb": "ABCDEF" } } }),
            json!({ "color": { "auto": false, "rgb": null }, "nested": { "items": [null, { "keep": 1 }], "omit": null } }),
        ];
        for target in std::iter::once(None).chain(values.iter().map(Some)) {
            for source in std::iter::once(None).chain(values.iter().map(Some)) {
                let expected = reference(target, source);
                assert_eq!(merge_text_formatting(target, source), expected);
                let actual = merge_text_formatting_owned(target.cloned(), source);
                assert_eq!(actual, expected);
                assert_eq!(
                    serde_json::to_vec(&actual).unwrap(),
                    serde_json::to_vec(&expected).unwrap()
                );
                let inherited = reference(target, source);
                for direct in std::iter::once(None).chain(values.iter().map(Some)) {
                    assert_eq!(
                        merge_text_formatting_owned(inherited.clone(), direct),
                        reference(inherited.as_ref(), direct)
                    );
                }
            }
        }
    }

    #[test]
    fn paragraph_style_memo_tracks_table_context_values() {
        let definitions = json!({
            "styles": [
                { "styleId": "Shared", "type": "paragraph", "rPr": { "bold": true } },
                { "styleId": "shared", "type": "paragraph", "rPr": { "bold": false } }
            ]
        });
        let mut styles = StyleResolver::new(Some(&definitions));
        for context in [
            None,
            Some(Value::Null),
            Some(json!({})),
            Some(json!({ "alignment": "center", "runProperties": { "bold": false } })),
            Some(json!({ "alignment": "right", "runProperties": { "bold": false } })),
            Some(
                json!({ "spaceBefore": -0.0, "runProperties": { "fontSize": -0.0 }, "tabs": [{ "position": -0.0 }] }),
            ),
            Some(
                json!({ "spaceBefore": 0.0, "runProperties": { "fontSize": 0.0 }, "tabs": [{ "position": 0.0 }] }),
            ),
            None,
        ] {
            let previous = styles.set_table_paragraph_formatting(context.clone());
            if previous.is_some() != context.is_some()
                || serde_json::to_vec(&previous).unwrap() != serde_json::to_vec(&context).unwrap()
            {
                assert_eq!(styles.memo.state.lock().unwrap().bytes, 0);
            }
            let cached: Vec<_> = [None, Some("Missing"), Some("Shared"), Some("shared")]
                .into_iter()
                .map(|id| {
                    let resolved = styles.resolve_paragraph_style(id);
                    let (paragraph, run) = styles.resolve_paragraph_style_uncached(id);
                    assert_eq!(resolved.paragraph, paragraph);
                    assert_eq!(
                        serde_json::to_vec(&resolved.paragraph).unwrap(),
                        serde_json::to_vec(&paragraph).unwrap()
                    );
                    assert_eq!(resolved.run.as_deref(), run.as_ref());
                    (id, resolved)
                })
                .collect();
            let bytes = styles.memo.state.lock().unwrap().bytes;
            let same = styles.set_table_paragraph_formatting(context.clone());
            assert_eq!(same, context);
            assert_eq!(styles.memo.state.lock().unwrap().bytes, bytes);
            styles.restore_table_paragraph_formatting(same);
            assert_eq!(styles.memo.state.lock().unwrap().bytes, bytes);
            for (id, resolved) in cached {
                assert!(Arc::ptr_eq(&resolved, &styles.resolve_paragraph_style(id)));
            }
        }
    }

    #[test]
    fn seeds_both_row_revisions_and_prefers_a_primary_deletion() {
        let table = json!({"rows": [
            {"cells": [], "structuralChange": {
                "type": "tableRowInsertion", "info": {"id": 7, "author": "Alice"}
            }, "structuralDeletion": {"id": 8, "author": "Carol"}},
            {"cells": [], "structuralChange": {
                "type": "tableRowDeletion", "info": {"id": 9, "author": "Bob"}
            }, "structuralDeletion": {"id": 8, "author": "Carol"}},
            {"cells": [], "structuralDeletion": {"id": 8, "author": "Carol"}}
        ]});
        let projected = project_table(&table, &StyleResolver::new(None), None, 12);
        let rows = &projected.rows;
        assert_eq!(rows[0].attrs["trIns"]["author"], "Alice");
        assert_eq!(rows[0].attrs["trDel"]["author"], "Carol");
        assert_eq!(rows[1].attrs["trDel"]["author"], "Bob");
        assert_eq!(rows[2].attrs["trDel"]["author"], "Carol");
    }

    #[test]
    fn table_lowering_preserves_reference_payloads_and_synthetic_stories() {
        let paragraph = |id, text| {
            json!({
                "type": "paragraph", "paraId": id,
                "content": [{ "type": "run", "content": [{ "type": "text", "text": text }] }]
            })
        };
        let nested = json!({
            "type": "table", "columnWidths": [900.0],
            "rows": [
                { "cells": [{ "content": [paragraph("10000002", "inner")] }] },
                { "cells": [] }
            ]
        });
        let mut table = json!({
            "type": "table",
            "formatting": {
                "look": { "firstRow": true },
                "borders": { "top": { "style": "single", "color": { "rgb": "123456", "omit": null } } },
                "floating": { "items": [null, { "keep": 1, "omit": null }], "omit": null }
            },
            "propertyChanges": [null, { "keep": 1, "omit": null }],
            "rows": [
                {
                    "formatting": { "header": true, "height": { "value": 200.0, "omit": null } },
                    "propertyChanges": [null, { "keep": false, "omit": null }],
                    "cells": [
                        {
                            "formatting": { "gridSpan": 2, "vMerge": "restart" },
                            "propertyChanges": [null, { "nested": { "keep": 0, "omit": null } }],
                            "content": [paragraph("10000001", "before"), nested, paragraph("10000003", "after")]
                        },
                        { "content": [] }
                    ]
                },
                { "cells": [
                    { "formatting": { "gridSpan": 2, "vMerge": "continue" }, "content": [paragraph("10000004", "skip")] },
                    { "content": [paragraph("10000005", "right")] }
                ] },
                { "cells": [] }
            ]
        });
        let continuation = json!({
            "type": "table", "columnWidths": [100.0, 200.0, 300.0],
            "rows": [
                { "cells": [{ "formatting": { "gridSpan": 3, "vMerge": "restart" }, "content": [] }] },
                { "cells": [{ "formatting": { "gridSpan": 3, "vMerge": "continue" }, "content": [] }] }
            ]
        });
        let reference = |table: &ProjectedTable<'_>, parent: &str, table_index| {
            let rows: Vec<_> = table
                .rows
                .iter()
                .enumerate()
                .map(|(row_index, row)| {
                    json!({
                        "trPr": value_from_map(&row.attrs),
                        "cells": row.cells.iter().enumerate().map(|(cell_index, cell)| {
                            json!({
                                "tcPr": value_from_map(&cell.attrs),
                                "story": table_cell_story_id(parent, table_index, row_index, cell_index)
                            })
                        }).collect::<Vec<_>>()
                    })
                })
                .collect();
            let tbl_pr = structural_attrs(table.attrs.clone(), &["columnWidths"]);
            let mut grid = table
                .attrs
                .get("columnWidths")
                .and_then(Value::as_array)
                .cloned()
                .unwrap_or_default();
            grid.iter_mut().for_each(drop_nulls_in_place);
            map_from_value(json!({ "tblPr": value_from_map(&tbl_pr), "grid": grid, "rows": rows }))
        };
        for grid in [
            None,
            Some(Value::Null),
            Some(json!("invalid")),
            Some(json!([])),
            Some(json!([1200.0, 1800.0, 2000.0])),
            Some(json!([-0.0, 0.0, 1.0])),
            Some(
                json!([1200.0, null, { "items": [null, { "keep": 1, "omit": null }], "omit": null }]),
            ),
        ] {
            table.as_object_mut().unwrap().remove("columnWidths");
            if let Some(grid) = grid {
                table
                    .as_object_mut()
                    .unwrap()
                    .insert("columnWidths".to_owned(), grid);
            }
            let package = json!({ "document": { "content": [
                table, continuation, { "type": "table", "rows": [] }
            ] } });
            let (context, _) = lower_package(&package, BTreeMap::new(), 0);
            assert_eq!(
                context
                    .plans
                    .iter()
                    .map(|plan| plan.story_id.as_str())
                    .collect::<Vec<_>>(),
                [
                    "body",
                    "body:t0:r0c0",
                    "body:t0:r0c0:t0:r0c0",
                    "body:t0:r0c0:t0:r1c0",
                    "body:t0:r0c1",
                    "body:t0:r1c0",
                    "body:t0:r2c0",
                    "body:t1:r0c0",
                ]
            );
            for (parent, table_index, source) in [
                ("body", 0, &table),
                (
                    "body:t0:r0c0",
                    0,
                    &table["rows"][0]["cells"][0]["content"][1],
                ),
                ("body", 1, &continuation),
                ("body", 2, &package["document"]["content"][2]),
            ] {
                let projected = project_table(source, &context.styles, None, 12);
                let plan = context
                    .plans
                    .iter()
                    .find(|plan| plan.story_id == parent)
                    .unwrap();
                let actual = plan
                    .units
                    .iter()
                    .filter_map(|unit| match &unit.content {
                        UnitContent::Embed { kind, payload } if kind == "table" => Some(payload),
                        _ => None,
                    })
                    .nth(table_index)
                    .unwrap();
                let expected = reference(&projected, parent, table_index);
                assert_eq!(actual, &expected);
                assert_eq!(
                    serde_json::to_vec(actual).unwrap(),
                    serde_json::to_vec(&expected).unwrap()
                );
            }
            let projected = project_table(&table, &context.styles, None, 12);
            let source_content = table["rows"][0]["cells"][0]["content"].as_array().unwrap();
            let Cow::Borrowed(content) = &projected.rows[0].cells[0].content else {
                panic!("nonempty source content must be borrowed");
            };
            assert!(std::ptr::eq(*content, source_content.as_slice()));
            assert_eq!(projected.rows[0].cells[0].attrs["rowspan"], json!(2));
            assert_eq!(projected.rows[0].cells[0].attrs["colspan"], json!(2.0));
            assert_eq!(projected.rows[1].cells.len(), 1);
            for cell in [&projected.rows[0].cells[1], &projected.rows[2].cells[0]] {
                assert!(matches!(&cell.content, Cow::Owned(_)));
                assert_eq!(
                    cell.content.as_ref(),
                    &[json!({ "type": "paragraph", "content": [] })]
                );
            }
            for story in [
                "body:t0:r0c0:t0:r1c0",
                "body:t0:r0c1",
                "body:t0:r2c0",
                "body:t1:r0c0",
            ] {
                let plan = context
                    .plans
                    .iter()
                    .find(|plan| plan.story_id == story)
                    .unwrap();
                assert_eq!(plan.units.len(), 1);
                let unit = &plan.units[0];
                assert_eq!(unit.pm_size, 1);
                assert!(unit.attrs.is_empty());
                assert!(unit.marks.is_empty());
                let UnitContent::Embed { kind, payload } = &unit.content else {
                    panic!("an empty cell must contain a pilcrow");
                };
                assert_eq!(kind, "pilcrow");
                assert_eq!(payload["paraId"], json!(format!("{story}:p0")));
                assert!(payload.get(SOURCE_PARA_ID).is_none());
                assert!(payload.get(PARA_ORIGIN).is_none());
            }
            let batches = |context: LoweringContext| {
                context
                    .plans
                    .into_iter()
                    .map(|plan| seed_plan(plan, None).unwrap())
                    .collect::<Vec<_>>()
            };
            let expected = batches(context);
            for _ in 0..2 {
                assert_eq!(
                    batches(lower_package(&package, BTreeMap::new(), 0).0),
                    expected
                );
            }
        }
    }

    #[test]
    fn table_cell_paragraph_styles_preserve_body_and_nested_table_formatting() {
        let runs: String = (0..32)
            .map(|index| {
                format!(
                    r#"<w:r><w:rPr><w:b w:val="{}"/></w:rPr><w:t>Same{index}😀</w:t></w:r>"#,
                    u8::from(index % 2 == 0)
                )
            })
            .collect();
        let paragraph = |id| {
            fixture::para(
                id,
                &format!(r#"<w:pPr><w:pStyle w:val="Shared"/></w:pPr>{runs}"#),
            )
        };
        let nested = format!(
            r#"<w:tbl><w:tblPr><w:tblStyle w:val="Inner"/></w:tblPr><w:tblGrid><w:gridCol w:w="1000"/></w:tblGrid><w:tr><w:tc>{}</w:tc></w:tr></w:tbl>"#,
            paragraph("10000004")
        );
        let table = format!(
            r#"<w:tbl><w:tblPr><w:tblStyle w:val="Cells"/><w:tblLook w:val="0780"/></w:tblPr><w:tblGrid><w:gridCol w:w="2000"/><w:gridCol w:w="2000"/><w:gridCol w:w="2000"/><w:gridCol w:w="2000"/></w:tblGrid><w:tr><w:tc>{}{}{nested}{}</w:tc><w:tc>{}</w:tc><w:tc>{}</w:tc><w:tc>{}{}</w:tc></w:tr></w:tbl>"#,
            paragraph("10000002"),
            paragraph("10000003"),
            paragraph("10000005"),
            paragraph("10000009"),
            paragraph("1000000A"),
            paragraph("10000006"),
            paragraph("10000007")
        );
        let styles = format!(
            r#"<w:styles {}><w:docDefaults><w:pPrDefault><w:pPr><w:jc w:val="left"/><w:spacing w:before="10"/><w:ind w:right="80"/></w:pPr></w:pPrDefault><w:rPrDefault><w:rPr><w:sz w:val="22"/></w:rPr></w:rPrDefault></w:docDefaults><w:style w:type="paragraph" w:default="1" w:styleId="Normal"><w:pPr><w:spacing w:after="100"/></w:pPr></w:style><w:style w:type="paragraph" w:styleId="Shared"><w:basedOn w:val="Normal"/><w:rPr><w:b/></w:rPr></w:style><w:style w:type="character" w:default="1" w:styleId="DefaultCharacter"><w:rPr><w:i/></w:rPr></w:style><w:style w:type="table" w:styleId="Cells"><w:pPr><w:ind w:right="240"/></w:pPr><w:tblStylePr w:type="firstCol"><w:pPr><w:jc w:val="center"/><w:spacing w:before="200"/></w:pPr></w:tblStylePr><w:tblStylePr w:type="lastCol"><w:pPr><w:jc w:val="right"/><w:spacing w:before="400"/></w:pPr></w:tblStylePr></w:style><w:style w:type="table" w:styleId="Inner"><w:pPr><w:jc w:val="both"/><w:spacing w:before="600"/><w:ind w:right="600"/></w:pPr></w:style></w:styles>"#,
            fixture::namespaces()
        );
        let body = format!("{}{table}{}", paragraph("10000001"), paragraph("10000008"));
        let bytes = fixture::Package::new(&body).styles(&styles).bytes();
        let lowered = lower_docx(parse_docx_for_edit(&bytes).unwrap(), None, 0).unwrap();
        assert_eq!(
            lowered
                .context
                .plans
                .iter()
                .map(|plan| plan.story_id.as_str())
                .collect::<Vec<_>>(),
            [
                "body",
                "body:t0:r0c0",
                "body:t0:r0c0:t0:r0c0",
                "body:t0:r0c1",
                "body:t0:r0c2",
                "body:t0:r0c3",
            ]
        );
        for plan in &lowered.context.plans {
            for (index, unit) in plan
                .units
                .iter()
                .filter(|unit| matches!(&unit.content, UnitContent::Text(_)))
                .enumerate()
            {
                let index = index % 32;
                let UnitContent::Text(text) = &unit.content else {
                    unreachable!();
                };
                assert_eq!(text, &format!("Same{index}😀"));
                assert_eq!(unit.pm_size, utf16_len(text));
                let mut expected =
                    JsonObject::from([("fontSize".to_owned(), json!({ "size": 22.0 }))]);
                if index % 2 == 0 {
                    expected.insert("bold".to_owned(), Value::Bool(true));
                }
                assert_eq!(unit.attrs, expected);
            }
        }
        let actual: BTreeMap<_, Vec<_>> = lowered
            .context
            .plans
            .iter()
            .map(|plan| {
                let attrs = plan
                    .units
                    .iter()
                    .filter_map(|unit| match &unit.content {
                        UnitContent::Embed { kind, payload } if kind == "pilcrow" => {
                            Some(value_from_map(payload))
                        }
                        _ => None,
                    })
                    .collect();
                (plan.story_id.clone(), attrs)
            })
            .collect();
        let expected = |alignment, before, right, id| {
            json!({
                "paraId": id,
                "sourceParaId": id,
                "alignment": alignment,
                "spaceBefore": before,
                "spaceAfter": 100.0,
                "indentRight": right,
                "hangingIndent": false,
                "defaultTextFormatting": { "fontSize": 22.0, "bold": true, "italic": true },
                "pStyle": "Shared",
                "_originalFormatting": { "styleId": "Shared" },
                "_originalRunBoundaries": (0..32).map(|index| json!({
                    "text": format!("Same{index}😀"),
                    "formatting": { "bold": index % 2 == 0 },
                    "marksKey": if index % 2 == 0 {
                        r#"bold:{}|fontSize:{"size":22,"sizeCs":null}"#
                    } else {
                        r#"fontSize:{"size":22,"sizeCs":null}"#
                    }
                })).collect::<Vec<_>>()
            })
        };
        assert_eq!(
            actual,
            BTreeMap::from([
                (
                    "body".to_owned(),
                    vec![
                        expected("left", 10.0, 80.0, "10000001"),
                        expected("left", 10.0, 80.0, "10000008"),
                    ],
                ),
                (
                    "body:t0:r0c0".to_owned(),
                    vec![
                        expected("center", 200.0, 240.0, "10000002"),
                        expected("center", 200.0, 240.0, "10000003"),
                        expected("center", 200.0, 240.0, "10000005"),
                    ],
                ),
                (
                    "body:t0:r0c0:t0:r0c0".to_owned(),
                    vec![expected("both", 600.0, 600.0, "10000004")],
                ),
                (
                    "body:t0:r0c1".to_owned(),
                    vec![expected("left", 10.0, 240.0, "10000009")],
                ),
                (
                    "body:t0:r0c2".to_owned(),
                    vec![expected("left", 10.0, 240.0, "1000000A")],
                ),
                (
                    "body:t0:r0c3".to_owned(),
                    vec![
                        expected("right", 400.0, 240.0, "10000006"),
                        expected("right", 400.0, 240.0, "10000007"),
                    ],
                ),
            ])
        );
        let expected = EditingDoc::new(74105);
        seed_parsed_docx_with(&expected, parse_docx_for_edit(&bytes).unwrap(), None).unwrap();
        for _ in 0..3 {
            let actual = EditingDoc::new(74105);
            seed_parsed_docx_with(&actual, parse_docx_for_edit(&bytes).unwrap(), None).unwrap();
            assert_eq!(
                actual.encode_state_as_update_v1(),
                expected.encode_state_as_update_v1()
            );
            assert_eq!(
                actual.encode_state_vector_v1(),
                expected.encode_state_vector_v1()
            );
        }
    }

    #[test]
    fn paragraph_attrs_preserve_list_values_and_recursive_null_removal() {
        let paragraph = json!({
            "paraId": "12345678",
            "textId": "ABCDEF01",
            "formatting": {
                "styleId": "List",
                "numPr": { "numId": 5, "ilvl": null, "nested": { "keep": 1, "omit": null } },
                "numPrFromStyle": { "numId": 5, "ilvl": null },
                "nested": { "omit": null, "items": [null, { "keep": false, "omit": null }] },
                "omit": null
            },
            "listRendering": {
                "numFmt": "decimal",
                "isBullet": false,
                "marker": "5.",
                "markerHidden": true,
                "markerFontFamily": "Example",
                "markerFontSize": 12,
                "markerBold": false,
                "markerItalic": true,
                "markerColor": { "rgb": "123456", "themeColor": null },
                "markerSuffix": "tab",
                "levelNumFmts": ["decimal", null, { "format": "bullet", "omit": null }],
                "abstractNumId": 0,
                "startOverride": 5
            },
            "content": []
        });
        let actual = paragraph_attrs(&paragraph, &StyleResolver::new(None), &[], &[], None);
        let expected: JsonObject = serde_json::from_str(
            r#"{
            "paraId": "12345678",
            "textId": "ABCDEF01",
            "styleId": "List",
            "numPr": { "numId": 5, "nested": { "keep": 1 } },
            "numPrFromStyle": { "numId": 5 },
            "listNumFmt": "decimal",
            "listIsBullet": false,
            "listMarker": "5.",
            "listMarkerHidden": true,
            "listMarkerFontFamily": "Example",
            "listMarkerFontSize": 12.0,
            "listMarkerBold": false,
            "listMarkerItalic": true,
            "listMarkerColor": { "rgb": "123456" },
            "listMarkerSuffix": "tab",
            "listLevelNumFmts": ["decimal", null, { "format": "bullet" }],
            "listAbstractNumId": 0,
            "listStartOverride": 5,
            "_originalFormatting": {
                "styleId": "List",
                "numPr": { "numId": 5, "nested": { "keep": 1 } },
                "numPrFromStyle": { "numId": 5 },
                "nested": { "items": [null, { "keep": false }] }
            },
            "alignment": null,
            "spaceBefore": null,
            "spaceAfter": null,
            "spaceBeforeLines": null,
            "spaceAfterLines": null,
            "beforeAutospacing": null,
            "afterAutospacing": null,
            "lineSpacing": null,
            "lineSpacingRule": null,
            "indentRight": null,
            "borders": null,
            "shading": null,
            "tabs": null,
            "pageBreakBefore": null,
            "keepNext": null,
            "keepLines": null,
            "widowControl": null,
            "snapToGrid": null,
            "autoSpaceDE": null,
            "autoSpaceDN": null,
            "adjustRightInd": null,
            "outlineLevel": null,
            "bidi": null,
            "spacingExplicit": null,
            "indentLeft": null,
            "indentFirstLine": null,
            "hangingIndent": false,
            "defaultTextFormatting": null
        }"#,
        )
        .unwrap();
        assert_eq!(actual, expected);
        assert_eq!(
            serde_json::to_string(&actual).unwrap(),
            serde_json::to_string(&expected).unwrap()
        );
    }

    use super::*;

    fn seeded_sharing(bytes: &[u8], sharing: bool, generation: Option<&str>) -> EditingDoc {
        let doc = EditingDoc::new(1);
        UNSHARED_SEED_ATTRS.with(|unshared| unshared.set(!sharing));
        let seeded = match generation {
            Some(generation) => seed_from_docx_with_generation(&doc, bytes, generation),
            None => seed_from_docx(&doc, bytes),
        };
        UNSHARED_SEED_ATTRS.with(|unshared| unshared.set(false));
        seeded.unwrap();
        doc
    }

    const GENERATION: &str = "shared-attributes";

    fn seed_bytes(bytes: &[u8], sharing: bool, generation: Option<&str>) -> Vec<u8> {
        seeded_sharing(bytes, sharing, generation).encode_state_as_update_v1()
    }

    fn body_attributes(doc: &EditingDoc, text: &str) -> Attrs {
        let txn = doc.yrs_doc().transact();
        let body = crate::story_ref(&txn, "body").unwrap();
        yrs::Text::diff(&body, &txn, yrs::types::text::YChange::identity)
            .into_iter()
            .find_map(|op| match op.insert {
                Out::Any(Any::String(chunk)) if chunk.contains(text) => {
                    Some(op.attributes.map(|attrs| *attrs).unwrap_or_default())
                }
                _ => None,
            })
            .unwrap_or_else(|| panic!("no body text holds {text:?}"))
    }

    fn font_family(doc: &EditingDoc, text: &str) -> Arc<HashMap<String, Any>> {
        match body_attributes(doc, text).remove("fontFamily") {
            Some(Any::Map(font)) => font,
            other => panic!("{text}: fontFamily is {other:?}"),
        }
    }

    #[test]
    fn seeded_bytes_match_with_and_without_shared_attributes() {
        let formatted = concat!(
            r#"<w:rPr><w:rFonts w:ascii="Arial" w:hAnsi="Arial"/><w:b/><w:color w:val="C00000"/>"#,
            r#"<w:sz w:val="28"/><w:highlight w:val="yellow"/><w:u w:val="single" w:color="00B050"/>"#,
            r#"<w:rPrChange w:id="8" w:author="A" w:date="2024-01-01T00:00:00Z"><w:rPr><w:i/></w:rPr></w:rPrChange></w:rPr>"#,
        );
        let other = r#"<w:rPr><w:rFonts w:ascii="Courier New" w:hAnsi="Courier New"/><w:i/><w:color w:val="0000FF"/></w:rPr>"#;
        let spaced =
            r#"<w:pPr><w:spacing w:before="120" w:after="240"/><w:ind w:left="720"/></w:pPr>"#;
        let body = [
            fixture::para(
                "00000001",
                &format!(
                    r#"{spaced}<w:r>{formatted}<w:t>First</w:t></w:r>{plain}<w:r>{formatted}<w:t>Second</w:t></w:r><w:r>{other}<w:t>Other</w:t></w:r><w:r>{formatted}<w:br/></w:r>{image}"#,
                    plain = fixture::run(" plain "),
                    image = fixture::image("rIdImage", "Picture"),
                ),
            ),
            fixture::para(
                "00000002",
                &format!(
                    r#"{spaced}<w:r>{formatted}<w:t>Third</w:t></w:r><w:r>{other}<w:t>Again</w:t></w:r>"#
                ),
            ),
            fixture::para(
                "00000003",
                &format!(
                    r#"<w:ins w:id="7" w:author="A" w:date="2024-01-01T00:00:00Z"><w:r>{formatted}<w:t>Inserted</w:t></w:r></w:ins>"#
                ),
            ),
        ]
        .concat();
        let custom = fixture::Package::new(&body)
            .rel("rIdImage", "image", "media/image1.png")
            .bytes();
        for bytes in [custom.clone(), fixture::principal_docx()] {
            assert_eq!(
                seed_bytes(&bytes, true, Some(GENERATION)),
                seed_bytes(&bytes, false, Some(GENERATION)),
                "sharing attribute allocations changed the seeded bytes"
            );
        }
        assert_ne!(
            seed_bytes(&custom, false, None),
            seed_bytes(&custom, false, None),
            "fresh generations no longer make independent seeds differ"
        );
        assert_eq!(
            seed_bytes(&custom, false, Some(GENERATION)),
            seed_bytes(&custom, false, Some(GENERATION)),
            "a fixed generation does not make unshared seeds identical"
        );
        let shared = seeded_sharing(&custom, true, Some(GENERATION));
        let shared_first = font_family(&shared, "First");
        let shared_third = font_family(&shared, "Third");
        assert!(Arc::ptr_eq(&shared_first, &shared_third));
        let unshared = seeded_sharing(&custom, false, Some(GENERATION));
        let unshared_first = font_family(&unshared, "First");
        let unshared_third = font_family(&unshared, "Third");
        assert_eq!(unshared_first, unshared_third);
        assert!(!Arc::ptr_eq(&unshared_first, &unshared_third));
    }

    /// The body paragraph marks' `key` entries: the stored key's address and its map value.
    fn mark_maps(doc: &EditingDoc, key: &str) -> Vec<(usize, Arc<HashMap<String, Any>>)> {
        let txn = doc.yrs_doc().transact();
        let body = crate::story_ref(&txn, "body").unwrap();
        yrs::Text::diff(&body, &txn, yrs::types::text::YChange::identity)
            .into_iter()
            .filter_map(|op| match op.insert {
                Out::YMap(mark) if crate::is_pilcrow(&mark, &txn) => {
                    let entry = YrsMap::iter(&mark, &txn)
                        .find(|(name, _)| *name == key)
                        .map(|(name, value)| (name.as_ptr() as usize, value));
                    match entry {
                        Some((address, Out::Any(Any::Map(value)))) => Some((address, value)),
                        _ => None,
                    }
                }
                _ => None,
            })
            .collect()
    }

    /// Every entry of each body paragraph mark.
    fn mark_entries(doc: &EditingDoc) -> Vec<HashMap<String, Any>> {
        let txn = doc.yrs_doc().transact();
        let body = crate::story_ref(&txn, "body").unwrap();
        yrs::Text::diff(&body, &txn, yrs::types::text::YChange::identity)
            .into_iter()
            .filter_map(|op| match op.insert {
                Out::YMap(mark) if crate::is_pilcrow(&mark, &txn) => Some(
                    YrsMap::iter(&mark, &txn)
                        .map(|(key, value)| match value {
                            Out::Any(value) => (key.to_owned(), value),
                            _ => panic!("{key}: the mark holds a shared type"),
                        })
                        .collect(),
                ),
                _ => None,
            })
            .collect()
    }

    #[test]
    fn seeded_bytes_match_with_and_without_shared_embed_values() {
        let styles = format!(
            r#"<w:styles {}><w:style w:type="paragraph" w:default="1" w:styleId="Normal"><w:name w:val="Normal"/></w:style><w:style w:type="paragraph" w:styleId="Shared"><w:basedOn w:val="Normal"/><w:pPr><w:jc w:val="center"/></w:pPr><w:rPr><w:b/></w:rPr></w:style></w:styles>"#,
            fixture::namespaces()
        );
        let body = ["00000001", "00000002", "00000003"]
            .map(|id| {
                fixture::para(
                    id,
                    r#"<w:pPr><w:pStyle w:val="Shared"/><w:spacing w:before="120" w:after="240"/></w:pPr><w:r><w:t>Styled</w:t></w:r>"#,
                )
            })
            .concat();
        let custom = fixture::Package::new(&body).styles(&styles).bytes();
        for bytes in [custom.clone(), fixture::principal_docx()] {
            assert_eq!(
                seed_bytes(&bytes, true, Some(GENERATION)),
                seed_bytes(&bytes, false, Some(GENERATION)),
                "sharing embed payload allocations changed the seeded bytes"
            );
        }
        let shared_doc = seeded_sharing(&custom, true, Some(GENERATION));
        let shared = mark_maps(&shared_doc, "_originalFormatting");
        assert_eq!(shared.len(), 3);
        for (address, value) in &shared[1..] {
            assert_eq!(*address, shared[0].0);
            assert!(Arc::ptr_eq(value, &shared[0].1));
        }
        let unshared_doc = seeded_sharing(&custom, false, Some(GENERATION));
        let unshared = mark_maps(&unshared_doc, "_originalFormatting");
        assert_eq!(unshared.len(), 3);
        for (address, value) in &unshared[1..] {
            assert_ne!(*address, unshared[0].0);
            assert_eq!(value, &unshared[0].1);
            assert!(!Arc::ptr_eq(value, &unshared[0].1));
        }
        let lowered = lower_docx(parse_docx_for_edit(&custom).unwrap(), None, 0).unwrap();
        let expected: Vec<HashMap<String, Any>> = lowered
            .context
            .plans
            .iter()
            .filter(|plan| plan.story_id == "body")
            .flat_map(|plan| &plan.units)
            .filter_map(|unit| match &unit.content {
                UnitContent::Embed { kind, payload } if kind == crate::PILCROW_KIND => Some(
                    payload
                        .iter()
                        .map(|(key, value)| (key.clone(), any_from_value(value.clone()).unwrap()))
                        .chain([(crate::KIND_KEY.to_owned(), Any::from(crate::PILCROW_KIND))])
                        .collect(),
                ),
                _ => None,
            })
            .collect();
        let pinned = [
            (crate::KIND_KEY, Any::from(crate::PILCROW_KIND)),
            ("pStyle", Any::from("Shared")),
            ("alignment", Any::from("center")),
            ("spaceBefore", Any::Number(120.0)),
            ("spaceAfter", Any::Number(240.0)),
            (
                "defaultTextFormatting",
                Any::Map(Arc::new(HashMap::from([(
                    "bold".to_owned(),
                    Any::Bool(true),
                )]))),
            ),
        ];
        assert_eq!(expected.len(), 3);
        for mark in &expected {
            for (key, value) in &pinned {
                assert_eq!(mark.get(*key), Some(value), "{key}");
            }
        }
        assert_eq!(mark_entries(&shared_doc), expected);
        assert_eq!(mark_entries(&unshared_doc), expected);
    }

    #[test]
    fn a_passed_package_digest_parses_like_the_parser_hashing_it() {
        let bytes = include_bytes!("../../../apps/demo/public/betteroffice-demo.docx");
        let (hashed, _) = docx_parse::parse_docx_s9_wire_parts_with_limits(
            bytes,
            docx_parse::S9ParseOptions {
                source_ordinals: true,
                ..docx_parse::S9ParseOptions::default()
            },
            &docx_parse::xml::ParseLimits::default(),
        )
        .unwrap();
        let (passed, _) = parse_docx_package_with_digest(bytes, package_digest(bytes)).unwrap();
        assert_eq!(
            serde_json::to_value(&passed).unwrap(),
            serde_json::to_value(&hashed).unwrap()
        );
    }

    #[test]
    fn seeding_data_urls_fails_on_an_image_part_that_cannot_be_read() {
        let mut state = 0x2545_f491_u32;
        let mut png = b"\x89PNG\r\n\x1a\n".to_vec();
        png.extend((0..8192).map(|_| {
            state ^= state << 13;
            state ^= state >> 17;
            state ^= state << 5;
            state as u8
        }));
        let mut bytes = ooxml_opc::rezip_parts(&[
            ("[Content_Types].xml".to_owned(), br#"<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/><Default Extension="png" ContentType="image/png"/><Override PartName="/word/document.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"/></Types>"#.to_vec()),
            ("_rels/.rels".to_owned(), br#"<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="word/document.xml"/></Relationships>"#.to_vec()),
            ("word/_rels/document.xml.rels".to_owned(), br#"<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rIdImage" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/image" Target="media/picture.png"/></Relationships>"#.to_vec()),
            ("word/media/picture.png".to_owned(), png.clone()),
            ("word/document.xml".to_owned(), br#"<w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships" xmlns:wp="http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing" xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" xmlns:pic="http://schemas.openxmlformats.org/drawingml/2006/picture"><w:body><w:p><w:r><w:drawing><wp:inline><wp:extent cx="914400" cy="457200"/><wp:docPr id="1" name="picture"/><a:graphic><a:graphicData uri="http://schemas.openxmlformats.org/drawingml/2006/picture"><pic:pic><pic:blipFill><a:blip r:embed="rIdImage"/></pic:blipFill></pic:pic></a:graphicData></a:graphic></wp:inline></w:drawing></w:r></w:p></w:body></w:document>"#.to_vec()),
        ])
        .unwrap();
        seed_with_layout_tokens(&EditingDoc::new(9), &bytes).unwrap();
        let late = &png[6000..6032];
        let at = bytes
            .windows(late.len())
            .position(|window| window == late)
            .expect("incompressible image bytes are stored verbatim");
        bytes[at + 16] ^= 0xff;
        assert!(seed_with_layout_tokens(&EditingDoc::new(10), &bytes).is_err());
    }

    #[test]
    fn a_seeded_image_names_its_part_and_resolves_in_any_replica_of_the_package() {
        let png = [0x89, b'P', b'N', b'G', 1, 2, 3, 4];
        let bytes = ooxml_opc::rezip_parts(&[
            ("[Content_Types].xml".to_owned(), br#"<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/><Default Extension="png" ContentType="image/png"/><Override PartName="/word/document.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"/></Types>"#.to_vec()),
            ("_rels/.rels".to_owned(), br#"<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="word/document.xml"/></Relationships>"#.to_vec()),
            ("word/_rels/document.xml.rels".to_owned(), br#"<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rIdImage" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/image" Target="media/picture.png"/></Relationships>"#.to_vec()),
            ("word/media/unused.png".to_owned(), vec![9; 16]),
            ("word/media/picture.png".to_owned(), png.to_vec()),
            ("word/document.xml".to_owned(), br#"<w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships" xmlns:wp="http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing" xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" xmlns:pic="http://schemas.openxmlformats.org/drawingml/2006/picture"><w:body><w:p><w:r><w:drawing><wp:inline><wp:extent cx="914400" cy="457200"/><wp:docPr id="1" name="picture"/><a:graphic><a:graphicData uri="http://schemas.openxmlformats.org/drawingml/2006/picture"><pic:pic><pic:blipFill><a:blip r:embed="rIdImage"/></pic:blipFill></pic:pic></a:graphicData></a:graphic></wp:inline></w:drawing></w:r></w:p></w:body></w:document>"#.to_vec()),
        ])
        .unwrap();
        let native = EditingDoc::new(6);
        seed_from_docx(&native, &bytes).unwrap();
        assert!(native.media_sources().is_empty());
        let seeded = EditingDoc::new(7);
        seed_with_layout_tokens(&seeded, &bytes).unwrap();
        let image_src = |doc: &EditingDoc| {
            let blocks = crate::bridge::yrs_doc_to_layout_blocks(
                doc,
                "body",
                &crate::bridge::RenderEnv {
                    media_tokens: true,
                    ..Default::default()
                },
            )
            .unwrap();
            let docx_layout::types::LayoutBlock::Paragraph(paragraph) = &blocks[0] else {
                panic!("the image paragraph stays a paragraph");
            };
            paragraph
                .runs
                .iter()
                .find_map(|run| match run {
                    docx_layout::types::Run::Image(image) => Some(image.src.clone()),
                    _ => None,
                })
                .unwrap()
        };
        assert_eq!(image_src(&seeded), "media:1");
        let data_url = "data:image/png;base64,iVBORwECAwQ=".to_owned();
        assert_eq!(image_src(&native), data_url);
        assert_eq!(
            seeded.media_table().unwrap().resolve("media:1"),
            Some(data_url.clone())
        );

        let state = seeded.encode_state_as_update_v1();
        assert!(
            state
                .windows(data_url.len())
                .any(|window| window == data_url.as_bytes())
        );

        let replica = EditingDoc::new(8);
        replica.apply_update_v1(&state).unwrap();
        assert!(replica.media_table().is_none());
        assert_eq!(image_src(&replica), data_url);
        replica.set_media_sources(
            crate::media::MediaSources::from_json(&seeded.media_sources().to_json()).unwrap(),
        );
        assert_eq!(image_src(&replica), "media:1");
        replica.retain_source_docx(bytes);
        assert_eq!(
            replica.media_table().unwrap().resolve("media:1"),
            Some(data_url)
        );
    }

    #[test]
    fn resolved_images_and_fonts_survive_media_projection() {
        let src = "data:image/png;base64,AQID";
        for with_field in [false, true] {
            let mut envelope = parse_docx_for_edit(include_bytes!(
                "../../../apps/demo/public/betteroffice-demo.docx"
            ))
            .unwrap();
            let mut content = vec![json!({
                "type": "run",
                "formatting": {"fontFamily": {"ascii": "Image Caption"}},
                "content": [{"type": "drawing", "image": {
                    "type": "image", "rId": "rIdImage", "src": src,
                    "size": {"width": 914400, "height": 457200},
                    "wrap": {"type": "inline"}
                }}]
            })];
            if with_field {
                content.push(json!({
                    "type": "simpleField", "instruction": " PAGE ", "fieldType": "PAGE",
                    "content": [{"type": "run", "content": [{"type": "text", "text": "1"}]}]
                }));
            }
            envelope.document.package.document.content = serde_json::from_value(json!([{
                "type": "paragraph", "paraId": "image", "content": content
            }]))
            .unwrap();
            envelope.document.package.media_entries = vec![(
                "word/media/image.png".to_owned(),
                Arc::new(docx_parse::media::MediaFile {
                    path: "word/media/image.png".to_owned(),
                    filename: Some("image.png".to_owned()),
                    mime_type: "image/png".to_owned(),
                    base64: "AQID".to_owned(),
                    data_url: src.to_owned(),
                }),
            )];
            let mut without_media = envelope.clone();
            without_media.document.package.media_entries.clear();
            let with_media_doc = EditingDoc::new(7);
            let without_media_doc = EditingDoc::new(7);
            let fonts = seed_parsed_docx_with(&with_media_doc, envelope, None).unwrap();
            assert_eq!(
                fonts,
                seed_parsed_docx_with(&without_media_doc, without_media, None).unwrap()
            );
            assert!(fonts.iter().any(|font| font == "Image Caption"));
            assert_eq!(
                with_media_doc.encode_state_as_update_v1(),
                without_media_doc.encode_state_as_update_v1()
            );
            let blocks = crate::bridge::yrs_doc_to_layout_blocks(
                &with_media_doc,
                "body",
                &crate::bridge::RenderEnv::default(),
            )
            .unwrap();
            let docx_layout::types::LayoutBlock::Paragraph(paragraph) = &blocks[0] else {
                panic!("image paragraph must remain a paragraph");
            };
            assert!(paragraph.runs.iter().any(|run| {
                matches!(run, docx_layout::types::Run::Image(image)
                    if image.src == src && image.width == 96.0 && image.height == 48.0)
            }));
        }
    }

    /// Run measurements match lowering for every content branch.
    #[test]
    fn run_content_measurements_match_lowering() {
        let contents = json!([
            null,
            {},
            {"type": "unknown"},
            {"type": "text"},
            {"type": "text", "text": null},
            {"type": "text", "text": 5},
            {"type": "text", "text": ""},
            {"type": "text", "text": "plain text"},
            {"type": "text", "text": "a😀b"},
            {"type": "tab"},
            {"type": "break"},
            {"type": "break", "breakType": null},
            {"type": "break", "breakType": 5},
            {"type": "break", "breakType": "textWrapping"},
            {"type": "break", "breakType": "page"},
            {"type": "break", "breakType": "column"},
            {"type": "break", "breakType": "unknown"},
            {"type": "softHyphen"},
            {"type": "noBreakHyphen"},
            {"type": "symbol"},
            {"type": "symbol", "char": ""},
            {"type": "symbol", "char": "invalid"},
            {"type": "symbol", "char": "D800"},
            {"type": "symbol", "char": "110000"},
            {"type": "symbol", "char": "100000000"},
            {"type": "symbol", "char": "0000"},
            {"type": "symbol", "char": "0041", "font": "Symbol"},
            {"type": "symbol", "char": "1f600"},
            {"type": "commentReference"},
            {"type": "commentReference", "id": null},
            {"type": "commentReference", "id": "1"},
            {"type": "drawing"},
            {"type": "drawing", "image": {"src": "image.png"}},
            {"type": "horizontalRule"},
            {"type": "horizontalRule", "rule": {"width": 5}},
            {"type": "shape"},
            {"type": "shape", "shape": {"type": "shape", "z": 1}},
            {"type": "chart"},
            {"type": "chart", "chart": {"type": "chart", "z": 2}},
            {"type": "footnoteRef"},
            {"type": "footnoteRef", "id": null},
            {"type": "footnoteRef", "id": "12"},
            {"type": "footnoteRef", "id": 12},
            {"type": "endnoteRef"},
            {"type": "endnoteRef", "id": null},
            {"type": "endnoteRef", "id": "12"},
            {"type": "endnoteRef", "id": false}
        ]);
        let marks = [mark("bold", vec![]), mark("hidden", vec![])];
        for source in [
            BTreeMap::new(),
            BTreeMap::from([
                (
                    r#"{"type":"shape","z":1}"#.to_owned(),
                    r#"{"z":1,"type":"shape"}"#.to_owned(),
                ),
                (
                    r#"{"type":"chart","z":2}"#.to_owned(),
                    r#"{"z":2,"type":"chart"}"#.to_owned(),
                ),
            ]),
        ] {
            for marks in [&[][..], marks.as_slice()] {
                for content in array(Some(&contents)) {
                    let units = run_content_to_units(content, marks, &source);
                    assert_eq!(run_content_unit_count(content), units.len(), "{content}");
                    assert_eq!(
                        run_content_width(content),
                        units.iter().map(unit_width).sum::<u32>(),
                        "{content}"
                    );
                }
            }
        }
    }

    /// JSON writers preserve escaping, number formatting, and entry order.
    #[test]
    fn json_writers_preserve_exact_text() {
        let value = json!({
            "array": [null, true, false, -0.0, 0, 1e21, 0.1, 5, {
                "a": "\"\\\n\r\t\u{0008}\u{000c}\u{0000}😀",
                "b": [[], {}]
            }],
            "key\"\\\n": "escaped"
        });
        assert_eq!(
            js_json(&value),
            r#"{"array":[null,true,false,0,0,1e+21,0.1,5,{"a":"\"\\\n\r\t\b\f\u0000😀","b":[[],{}]}],"key\"\\\n":"escaped"}"#
        );
        let entries = ordered_object([
            ("z", json!([5, {"a": 0.1, "b": null}])),
            ("a\"\\\n", json!("\"\\\n")),
            ("null", Value::Null),
        ]);
        assert_eq!(
            ordered_json(&entries),
            r#"{"z":[5,{"a":0.1,"b":null}],"a\"\\\n":"\"\\\n","null":null}"#
        );
        let ordered: OrderedValue = serde_json::from_str(
            r#"{"z":[null,true,false,-0.0,0,1e21,0.1,5,{"b":[],"a":"\"\\\n"}],"a":{}}"#,
        )
        .unwrap();
        assert_eq!(
            ordered.js_json(),
            r#"{"z":[null,true,false,0,0,1e+21,0.1,5,{"b":[],"a":"\"\\\n"}],"a":{}}"#
        );
    }

    /// Object nulls disappear while array nulls and empty containers remain.
    #[test]
    fn map_from_value_preserves_array_nulls() {
        let value = json!({
            "a": null,
            "b": {
                "a": null,
                "b": [null, {"a": null, "b": 0}, [null, {"a": null, "b": false}]]
            },
            "c": [null, {}, []],
            "d": {},
            "e": []
        });
        assert_eq!(
            value_from_map(&map_from_value(value)),
            json!({
                "b": {"b": [null, {"b": 0}, [null, {"b": false}]]},
                "c": [null, {}, []],
                "d": {},
                "e": []
            })
        );
        for value in [
            Value::Null,
            json!(false),
            json!(5),
            json!("text"),
            json!([null, {"a": null}]),
        ] {
            assert_eq!(map_from_value(value), JsonObject::new());
        }
    }

    #[test]
    fn source_json_preserves_wire_order_with_js_number_formatting() {
        let ordered: OrderedValue =
            serde_json::from_str(r#"{"type":"shape","z":1.0,"nested":{"b":2,"a":3}}"#).unwrap();
        let value = ordered.value();
        let mut source = BTreeMap::new();
        ordered.collect_source_json(&mut source);

        assert_eq!(
            source_json(&value, &source),
            r#"{"type":"shape","z":1,"nested":{"b":2,"a":3}}"#
        );
    }

    #[test]
    fn source_json_never_carries_source_ordinals() {
        let wire = r#"{"type":"shape","textBody":{"content":[{"type":"paragraph","sourceOrdinal":4}]},"z":1.0}"#;
        let ordered: OrderedValue = serde_json::from_str(wire).unwrap();
        let parsed: Value = serde_json::from_str(wire).unwrap();
        let mut source = BTreeMap::new();
        ordered.collect_source_json(&mut source);

        assert_eq!(
            source_json(&parsed, &source),
            r#"{"type":"shape","textBody":{"content":[{"type":"paragraph"}]},"z":1}"#
        );
        assert_eq!(
            source_json(&parsed, &BTreeMap::new()),
            r#"{"textBody":{"content":[{"type":"paragraph"}]},"type":"shape","z":1}"#
        );
    }

    fn widow_control_styles() -> Value {
        // Style chains are already merged: Body carries Normal's authored off,
        // while docDefaults sits under a style that leaves the toggle absent.
        json!({
            "docDefaults": { "pPr": { "widowControl": false } },
            "styles": [
                { "styleId": "Normal", "type": "paragraph", "default": true, "pPr": {} },
                { "styleId": "Body", "type": "paragraph", "pPr": { "widowControl": false } },
                { "styleId": "Quote", "type": "paragraph", "pPr": { "widowControl": true } }
            ]
        })
    }

    fn seeded_widow_control(styles: &StyleResolver, formatting: Value) -> Option<Value> {
        paragraph_attrs(
            &json!({ "formatting": formatting, "content": [] }),
            styles,
            &[],
            &[],
            None,
        )
        .get("widowControl")
        .cloned()
    }

    fn snap_grid_styles() -> Value {
        json!({
            "docDefaults": { "pPr": {} },
            "styles": [
                { "styleId": "Normal", "type": "paragraph", "default": true, "pPr": {} },
                { "styleId": "Body", "type": "paragraph", "pPr": { "snapToGrid": false } },
                { "styleId": "Quote", "type": "paragraph", "pPr": { "snapToGrid": true } }
            ]
        })
    }

    fn seeded_snap_to_grid(styles: &StyleResolver, formatting: Value) -> Option<Value> {
        paragraph_attrs(
            &json!({ "formatting": formatting, "content": [] }),
            styles,
            &[],
            &[],
            None,
        )
        .get("snapToGrid")
        .cloned()
    }

    #[test]
    fn snap_to_grid_is_seeded_from_the_style_and_direct_formatting() {
        let styles = StyleResolver::new(Some(&snap_grid_styles()));

        assert_eq!(seeded_snap_to_grid(&styles, json!({})), Some(Value::Null));
        assert_eq!(
            seeded_snap_to_grid(&styles, json!({ "styleId": "Body" })),
            Some(Value::Bool(false))
        );
        assert_eq!(
            seeded_snap_to_grid(&styles, json!({ "styleId": "Quote" })),
            Some(Value::Bool(true))
        );
        assert_eq!(
            seeded_snap_to_grid(&styles, json!({ "styleId": "Body", "snapToGrid": true })),
            Some(Value::Bool(true)),
            "a direct on overrides a style that opts out"
        );
        assert_eq!(
            seeded_snap_to_grid(&styles, json!({ "styleId": "Quote", "snapToGrid": false })),
            Some(Value::Bool(false)),
            "a direct off overrides a style that turns the toggle back on"
        );
    }

    #[test]
    fn widow_control_is_seeded_from_doc_defaults_the_style_and_direct_formatting() {
        let styles = StyleResolver::new(Some(&widow_control_styles()));

        assert_eq!(
            seeded_widow_control(&styles, json!({})),
            Some(Value::Bool(false)),
            "docDefaults reaches a paragraph whose style is silent"
        );
        assert_eq!(
            seeded_widow_control(&styles, json!({ "styleId": "Body" })),
            Some(Value::Bool(false))
        );
        assert_eq!(
            seeded_widow_control(&styles, json!({ "styleId": "Quote" })),
            Some(Value::Bool(true))
        );
        assert_eq!(
            seeded_widow_control(&styles, json!({ "styleId": "Body", "widowControl": true })),
            Some(Value::Bool(true))
        );
        assert_eq!(
            seeded_widow_control(
                &styles,
                json!({ "styleId": "Quote", "widowControl": false })
            ),
            Some(Value::Bool(false)),
            "a direct off overrides a style that turns the toggle back on"
        );
    }

    #[test]
    fn note_reference_boundaries_keep_source_text_and_story_placeholders() {
        for kind in ["footnoteRef", "endnoteRef"] {
            let run = json!({"type": "run", "content": [{"type": kind, "id": 12}]});
            let units = run_to_units(&run, None, &StyleResolver::new(None), &[], &BTreeMap::new());
            let boundary = run_boundary(&run, &units, &BTreeMap::new()).unwrap();
            assert_eq!(boundary["text"], "12");
            assert_eq!(boundary["storyText"], "\u{fffc}");
        }
    }

    #[test]
    fn note_ref_marks_seed_no_story_unit_and_land_in_the_run_boundary() {
        let styles = StyleResolver::new(None);
        for (content_type, note_type) in [
            ("footnoteRefMark", "footnote"),
            ("endnoteRefMark", "endnote"),
        ] {
            let run = json!({
                "type": "run",
                "formatting": { "styleId": "FootnoteReference" },
                "content": [{ "type": content_type }, { "type": content_type }],
            });
            let units = run_to_units(&run, None, &styles, &[], &BTreeMap::new());
            assert!(units.is_empty());
            let boundary = run_boundary(&run, &units, &BTreeMap::new()).unwrap();
            assert_eq!(
                boundary.get("noteMarks"),
                Some(&json!([note_type, note_type]))
            );
            assert_eq!(boundary.get("text"), Some(&Value::String(String::new())));
        }
    }

    #[test]
    fn flow_breaks_land_in_the_run_boundary_at_their_text_offset() {
        let styles = StyleResolver::new(None);
        let wrapping = json!({
            "type": "run",
            "content": [
                { "type": "text", "text": "AB" },
                { "type": "break", "breakType": "page" },
                { "type": "break", "breakType": "textWrapping" },
            ],
        });
        let units = run_to_units(&wrapping, None, &styles, &[], &BTreeMap::new());
        // A wrapping break is an inline unit, so the run keeps no boundary.
        assert!(run_boundary(&wrapping, &units, &BTreeMap::new()).is_none());

        let run = json!({
            "type": "run",
            "content": [
                { "type": "text", "text": "AB" },
                { "type": "break", "breakType": "page" },
                { "type": "text", "text": "C" },
                { "type": "break", "breakType": "column" },
            ],
        });
        let units = run_to_units(&run, None, &styles, &[], &BTreeMap::new());
        let boundary = run_boundary(&run, &units, &BTreeMap::new()).unwrap();
        assert_eq!(boundary.get("text"), Some(&json!("ABC")));
        assert_eq!(
            boundary.get("breaks"),
            Some(&json!([
                { "offset": 2, "type": "page" },
                { "offset": 3, "type": "column" },
            ]))
        );
    }

    #[test]
    fn reused_run_units_keep_comments_out_of_saved_boundaries() {
        let ParagraphUnits {
            units,
            comment_marks,
            ppr,
            ..
        } = paragraph_units(
            &json!({"content": [
                {"type": "commentRangeStart", "id": 7},
                {"type": "run", "formatting": {"bold": true}, "content": [
                    {"type": "text", "text": "A"},
                    {"type": "tab"},
                    {"type": "softHyphen"}
                ]},
                {"type": "commentRangeEnd", "id": 7},
                {"type": "run", "content": [{"type": "footnoteRef", "id": 12}]}
            ]}),
            &StyleResolver::new(None),
            None,
            &BTreeMap::new(),
        );
        assert_eq!(units.len(), 4);
        assert_eq!(
            comment_marks,
            [
                CommentMark {
                    unit: 0,
                    start: true,
                    id: "7".to_owned()
                },
                CommentMark {
                    unit: 3,
                    start: false,
                    id: "7".to_owned()
                },
            ]
        );
        assert_eq!(units[3].pm_size, 1);
        let boundaries = ppr["_originalRunBoundaries"].as_array().unwrap();
        assert_eq!(boundaries.len(), 2);
        assert_eq!(boundaries[0]["text"], "A\t\u{00ad}");
        assert_eq!(boundaries[0]["marksKey"], "bold:{}");
        assert_eq!(boundaries[1]["text"], "12");
    }

    #[test]
    fn opaque_drawings_seed_one_opaque_unit_and_lower_without_a_run() {
        let paragraph = json!({"type":"paragraph","paraId":"opaque","content": [{
            "type": "run",
            "content": [{"type": "opaqueDrawing", "kind": "object", "xml": "<w:object><o:OLEObject/></w:object>"}],
        }]});
        let ParagraphUnits { units, .. } = paragraph_units(
            &paragraph,
            &StyleResolver::new(None),
            None,
            &BTreeMap::new(),
        );
        assert_eq!(units.len(), 1);
        let UnitContent::Embed { kind, payload } = &units[0].content else {
            panic!("opaque drawing must seed an embed unit");
        };
        assert_eq!(kind, "opaqueDrawing");
        assert_eq!(payload["kind"], json!("object"));
        assert_eq!(payload["xml"], paragraph["content"][0]["content"][0]["xml"]);
        assert!(!payload.contains_key("preview"));
        assert_eq!(units[0].pm_size, 1);
        let document = seed_body(&[paragraph]);
        let (count, blocks) = rendered(&document);
        assert_eq!(count, 1);
        assert!(!blocks.contains("OLEObject"));
    }

    #[test]
    fn opaque_preview_media_does_not_count_toward_the_xml_seed_budget() {
        let xml = "<w:object><o:OLEObject/></w:object>";
        let content = json!({
            "type": "opaqueDrawing",
            "kind": "object",
            "xml": xml,
            "preview": {
                "type": "image",
                "rId": "rIdImage",
                "src": "x".repeat(OPAQUE_SEED_BUDGET_BYTES as usize + 1),
                "size": {"width": 914400, "height": 457200},
                "wrap": {"type": "inline"}
            }
        });
        assert_eq!(opaque_xml_bytes(&content), xml.len() as u64);
    }

    #[test]
    fn hyperlink_units_belong_to_the_comment_around_them() {
        let link = |text: &str| {
            json!({"type": "hyperlink", "href": "https://example.com/", "children": [
                {"type": "run", "content": [{"type": "text", "text": text}]}
            ]})
        };
        let ParagraphUnits {
            units,
            comment_marks,
            ..
        } = paragraph_units(
            &json!({"content": [
                {"type": "run", "content": [{"type": "text", "text": "See "}]},
                {"type": "commentRangeStart", "id": 7},
                link("the"),
                {"type": "commentRangeEnd", "id": 7},
                link(" link")
            ]}),
            &StyleResolver::new(None),
            None,
            &BTreeMap::new(),
        );
        assert_eq!(units.len(), 3);
        assert_eq!(units_text(&units), "See the link");
        assert!(
            units[1..]
                .iter()
                .all(|unit| unit.marks.iter().any(|mark| mark.name == "hyperlink"))
        );
        assert_eq!(
            comment_marks,
            [
                CommentMark {
                    unit: 1,
                    start: true,
                    id: "7".to_owned()
                },
                CommentMark {
                    unit: 2,
                    start: false,
                    id: "7".to_owned()
                },
            ]
        );
    }

    #[test]
    fn comment_coverage_follows_overlapping_and_cross_paragraph_markers() {
        let mut context = LoweringContext {
            package_depth: 0,
            styles: StyleResolver::new(None),
            theme: None,
            source_json: Arc::new(BTreeMap::new()),
            plans: Vec::new(),
            compatibility_mode: 12,
            root: "body".to_owned(),
            paragraphs: Vec::new(),
            opaque_sequences: Vec::new(),
            source: SourceStructure::default(),
            provenance: Provenance::default(),
            locators: HashMap::new(),
        };
        visit_story(
            &mut context,
            "body".to_owned(),
            &[
                json!({"type": "paragraph", "content": [
                    {"type": "commentRangeStart", "id": 3},
                    run("A"),
                    {"type": "commentRangeStart", "id": 4},
                    run("B"),
                    {"type": "commentRangeEnd", "id": 3},
                    run("C"),
                    {"type": "commentRangeEnd", "id": 4}
                ]}),
                json!({"type": "paragraph", "content": [
                    run("Before "),
                    {"type": "commentRangeStart", "id": 5},
                    run("first")
                ]}),
                json!({"type": "paragraph", "content": [
                    run("second"),
                    {"type": "commentRangeEnd", "id": 5},
                    run(" after "),
                    {"type": "commentRangeStart", "id": 6},
                    run("tail")
                ]}),
                json!({"type": "paragraph", "content": [
                    {"type": "commentRangeEnd", "id": 7},
                    {"type": "commentRangeStart", "id": 0},
                    run("😀"),
                    {"type": "commentRangeEnd", "id": 0},
                    run("!")
                ]}),
            ],
            StoryOptions {
                include_page_breaks: false,
                append_body_tail: false,
                seed_comments: true,
            },
        );
        assert_eq!(context.plans.len(), 1);
        assert_eq!(
            context.plans[0].comment_coverage,
            [
                ("3".to_owned(), vec![(0, 2)]),
                ("4".to_owned(), vec![(1, 3)]),
                ("5".to_owned(), vec![(11, 23)]),
                ("6".to_owned(), vec![(30, 34)]),
                ("0".to_owned(), vec![(35, 37)]),
            ]
        );
    }

    #[test]
    fn multi_digit_note_references_seed_one_position() {
        let styles = StyleResolver::new(None);
        let units = run_to_units(
            &json!({
                "type": "run",
                "content": [{ "type": "footnoteRef", "id": 12 }],
            }),
            None,
            &styles,
            &[],
            &BTreeMap::new(),
        );
        assert_eq!(units.len(), 1);
        assert_eq!(units[0].pm_size, 1);
    }

    #[test]
    fn widow_control_left_unauthored_anywhere_seeds_null() {
        let styles = StyleResolver::new(Some(&json!({
            "styles": [{ "styleId": "Normal", "type": "paragraph", "default": true, "pPr": {} }]
        })));

        assert_eq!(seeded_widow_control(&styles, json!({})), Some(Value::Null));
    }
}

#[cfg(test)]
mod shape_style_seed_tests {
    use super::*;

    fn package() -> Vec<u8> {
        let paragraph = r#"<w:p><w:pPr><w:pStyle w:val="Box"/></w:pPr><w:r><w:rPr><w:rStyle w:val="Accent"/></w:rPr><w:t>Styled box</w:t></w:r></w:p>"#;
        let drawing = format!(
            r#"<w:p><w:r><w:drawing><wp:inline><wp:extent cx="2743200" cy="1371600"/><wp:docPr id="1" name="Box"/><a:graphic><a:graphicData><wps:wsp><wps:cNvSpPr txBox="1"/><wps:spPr><a:prstGeom prst="rect"/></wps:spPr><wps:txbx><w:txbxContent>{paragraph}</w:txbxContent></wps:txbx><wps:bodyPr/></wps:wsp></a:graphicData></a:graphic></wp:inline></w:drawing></w:r></w:p>"#
        );
        let vml = format!(
            r#"<w:p><w:r><w:pict xmlns:v="urn:schemas-microsoft-com:vml"><v:shape id="VML" style="position:absolute;width:216pt;height:108pt"><v:textbox><w:txbxContent>{paragraph}</w:txbxContent></v:textbox></v:shape></w:pict></w:r></w:p>"#
        );
        fixture::Package::new(&format!(r#"{drawing}{vml}<w:sectPr><w:headerReference w:type="default" r:id="rHeader"/></w:sectPr>"#))
            .styles(r#"<w:styles xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"><w:docDefaults><w:rPrDefault><w:rPr><w:sz w:val="22"/></w:rPr></w:rPrDefault></w:docDefaults><w:style w:type="paragraph" w:styleId="Box"><w:rPr><w:rFonts w:ascii="Courier New" w:hAnsi="Courier New"/><w:sz w:val="30"/></w:rPr></w:style><w:style w:type="character" w:styleId="Accent"><w:rPr><w:b/></w:rPr></w:style></w:styles>"#)
            .part("header1.xml", "rHeader", "header", "header",
                &format!("<w:hdr {}>{drawing}{vml}</w:hdr>", fixture::NS)).bytes()
    }

    #[test]
    fn a_no_wrap_that_is_off_is_not_stored_with_a_text_box() {
        let stored = |off: &str| {
            let change = format!(
                r#"<w:tcPrChange w:id="9" w:author="A" w:date="2026-01-01T00:00:00Z"><w:tcPr>{off}</w:tcPr></w:tcPrChange>"#
            );
            let cells = [
                off.to_owned(),
                format!(r#"<w:tcW w:w="2000" w:type="dxa"/>{off}"#),
                change,
            ]
            .map(|properties| format!("<w:tc><w:tcPr>{properties}</w:tcPr><w:p/></w:tc>"));
            let body = format!(
                r#"<w:p><w:r><w:drawing><wp:inline><wp:extent cx="2743200" cy="1371600"/><wp:docPr id="1" name="Box"/><a:graphic><a:graphicData><wps:wsp><wps:cNvSpPr txBox="1"/><wps:spPr><a:prstGeom prst="rect"/></wps:spPr><wps:txbx><w:txbxContent><w:tbl><w:tblPr/><w:tblGrid>{}</w:tblGrid><w:tr>{}</w:tr></w:tbl><w:p/></w:txbxContent></wps:txbx><wps:bodyPr/></wps:wsp></a:graphicData></a:graphic></wp:inline></w:drawing></w:r></w:p>"#,
                r#"<w:gridCol w:w="2000"/>"#.repeat(3),
                cells.concat()
            );
            let doc = EditingDoc::new(82);
            crate::seed_from_docx(&doc, &fixture::Package::new(&body).bytes()).unwrap();
            payloads(&doc)
        };
        let off = stored(r#"<w:noWrap w:val="0"/>"#);
        assert!(off.iter().any(|(_, json)| json.contains("tableCell")));
        assert_eq!(off, stored(""));
        assert_ne!(off, stored("<w:noWrap/>"));
    }

    #[test]
    fn display_json_leaves_a_no_wrap_out_that_is_off_at_any_depth() {
        let nested = |off: bool| {
            let mut cell = json!({ "type": "tableCell", "content": [] });
            if off {
                cell["formatting"] = json!({ "noWrap": false });
            }
            for _ in 0..40 {
                cell = json!({
                    "type": "tableCell",
                    "content": [{ "type": "table", "rows": [{ "type": "tableRow", "cells": [cell] }] }]
                });
            }
            source_json(&cell, &BTreeMap::new())
        };
        assert_eq!(nested(true), nested(false));
    }

    fn payloads(doc: &EditingDoc) -> Vec<(String, String)> {
        let mut result = Vec::new();
        for story in doc.list_stories().stories {
            for segment in doc.story_segments(&story.story).unwrap() {
                if let crate::SegmentContent::OtherEmbed { payload, .. } = segment.content {
                    for key in ["shapeJson", "textBoxJson"] {
                        if let Some(Any::String(value)) = payload.get(key) {
                            result.push((key.to_owned(), value.to_string()));
                        }
                    }
                }
            }
        }
        result
    }

    fn source_payloads(value: &Value, source: &BTreeMap<String, String>, output: &mut Vec<String>) {
        match value {
            Value::Array(values) => {
                for value in values {
                    source_payloads(value, source, output);
                }
            }
            Value::Object(values) => {
                if value.get("type").and_then(Value::as_str) == Some("shape") {
                    output.push(source_json(value, source));
                }
                for (key, value) in values {
                    if matches!(key.as_str(), "shape" | "textBox") && value.is_object() {
                        output.push(source_json(value, source));
                    }
                    source_payloads(value, source, output);
                }
            }
            _ => {}
        }
    }

    fn save_authored_shapes(doc: &EditingDoc, bytes: &[u8]) -> Vec<u8> {
        fn replace(value: &mut Value, shapes: &mut std::collections::VecDeque<Value>) {
            match value {
                Value::Array(values) => {
                    for value in values {
                        replace(value, shapes);
                    }
                }
                Value::Object(values) => {
                    if values.get("type").and_then(Value::as_str) == Some("shape")
                        && values.contains_key("shape")
                    {
                        values.insert("shape".to_owned(), shapes.pop_front().unwrap());
                        return;
                    }
                    for child in values.values_mut() {
                        replace(child, shapes);
                    }
                }
                _ => {}
            }
        }
        let mut package =
            serde_json::to_value(parse_docx_for_edit(bytes).unwrap().document.package).unwrap();
        let mut shapes = payloads(doc)
            .into_iter()
            .filter(|(key, _)| key == "shapeJson")
            .map(|(_, json)| serde_json::from_str(&json).unwrap())
            .collect();
        replace(&mut package, &mut shapes);
        assert!(shapes.is_empty());
        let request = serde_json::from_value(json!({
            "determinism": {"seed": package_digest(bytes), "now": "2030-01-02T03:04:05.006Z"},
            "document": {
                "content": package["document"]["content"],
                "finalSectionProperties": package["document"]["finalSectionProperties"],
                "comments": package["document"]["comments"],
            },
            "headerEntries": package["headerEntries"],
            "relationshipEntries": package["relationshipEntries"],
            "selective": {"changedParaIds": []}, "options": {"updateModifiedDate": false}
        }))
        .unwrap();
        docx_parse::write_docx_s13(request, bytes).unwrap()
    }

    #[test]
    fn native_seed_keeps_source_writer_payloads_and_parsed_seed_has_no_resolver() {
        let bytes = package();
        let envelope = parse_docx_for_edit(&bytes).unwrap();
        let parsed = serde_json::to_value(&envelope).unwrap();
        let lowered = lower_docx(envelope, None, 0).unwrap();
        let mut expected = Vec::new();
        source_payloads(&parsed, &lowered.context.source_json, &mut expected);
        let native = EditingDoc::new(75370);
        seed_from_docx_with_generation(&native, &bytes, "boxes").unwrap();
        assert!(native.shape_style_resolver().is_some());
        let actual = payloads(&native);
        assert!(actual.len() >= 4);
        for (_, value) in &actual {
            assert!(
                expected.contains(value),
                "payload differs from source_json: {value}"
            );
        }
        let parsed = EditingDoc::new(75371);
        seed_parsed_docx_with(&parsed, parse_docx_for_edit(&bytes).unwrap(), None).unwrap();
        assert!(parsed.shape_style_resolver().is_none());
        assert_eq!(payloads(&parsed), actual);
        let saved = save_authored_shapes(&native, &bytes);
        assert_eq!(save_authored_shapes(&parsed, &bytes), saved);
        let cold = EditingDoc::new(75372);
        cold.apply_update_v1(&parsed.encode_state_as_update_v1())
            .unwrap();
        assert!(cold.shape_style_resolver().is_none());
        let env = crate::bridge::RenderEnv::default();
        assert_eq!(
            crate::bridge::yrs_doc_to_layout_blocks(&cold, "body", &env).unwrap(),
            crate::bridge::yrs_doc_to_layout_blocks(&parsed, "body", &env).unwrap()
        );
        assert_ne!(
            crate::bridge::yrs_doc_to_layout_blocks(&native, "body", &env).unwrap(),
            crate::bridge::yrs_doc_to_layout_blocks(&cold, "body", &env).unwrap()
        );
    }

    #[test]
    fn legacy_payload_writer_keeps_the_exact_source_json() {
        let text_box = json!({"content": [{"type": "paragraph", "formatting": {"styleId": "Box"},
            "content": [{"type": "run", "formatting": {"styleId": "Accent"},
                "content": [{"type": "text", "text": "Legacy"}]}]}], "width": 914400});
        let wire = format!("{{\"width\":914400,\"content\":{}}}", text_box["content"]);
        let source = BTreeMap::from([(serde_json::to_string(&text_box).unwrap(), wire.clone())]);
        let content = json!({"type": "opaqueDrawing", "kind": "pict", "xml": "<w:pict/>", "textBox": text_box});
        let units = run_content_to_units(&content, &[], &source);
        let UnitContent::Embed { payload, .. } = &units[0].content else {
            panic!("legacy embed")
        };
        assert_eq!(payload["textBoxJson"], source_json(&text_box, &source));
        assert_eq!(payload["textBoxJson"], wire);
        let doc = EditingDoc::new(75376);
        let styles = crate::shape_styles::for_package(&content, &StyleResolver::default()).unwrap();
        crate::shape_styles::seed(&doc, Some(&styles));
        assert_eq!(payload["textBoxJson"], wire);
        assert!(doc.shape_style_resolver().is_some());
    }

    #[test]
    fn no_text_boxes_seed_the_same_bytes_as_without_style_seeding() {
        let bytes = fixture::Package::new("<w:p><w:r><w:t>Body</w:t></w:r></w:p>").bytes();
        let with = EditingDoc::new(75373);
        let without = EditingDoc::new(75373);
        for (doc, enabled) in [(&with, true), (&without, false)] {
            seed_lowered(
                doc,
                lower_docx(parse_docx_for_edit(&bytes).unwrap(), None, 0).unwrap(),
                None,
                SeedMedia::AsParsed,
                enabled,
            )
            .unwrap();
        }
        let txn = with.yrs_doc().transact();
        assert_eq!(
            txn.get_map(crate::shape_styles::SHAPE_STYLES)
                .unwrap()
                .len(&txn),
            0
        );
        assert_eq!(
            with.encode_state_as_update_v1(),
            without.encode_state_as_update_v1()
        );
    }

    #[test]
    fn shared_bootstrap_and_removed_styles_keep_authored_state_and_saved_bytes() {
        let bytes = package();
        let source = EditingDoc::new(75374);
        seed_from_docx_with_generation(&source, &bytes, "boxes").unwrap();
        let repeat = EditingDoc::new(75374);
        seed_from_docx_with_generation(&repeat, &bytes, "boxes").unwrap();
        assert_eq!(
            source.encode_state_as_update_v1(),
            repeat.encode_state_as_update_v1()
        );
        let peer = EditingDoc::new(75375);
        let state = source.encode_state_as_update_v1();
        let prepared = peer
            .prepare_peer_bootstrap(
                &state,
                &source.encode_peer_metadata().unwrap(),
                Some(PackageBytes::from(bytes.as_slice())),
            )
            .unwrap();
        peer.install_peer_bootstrap(prepared, 0).unwrap();
        peer.load_state_v1(&state).unwrap();
        assert!(peer.shape_style_resolver().is_some());
        assert_eq!(payloads(&peer), payloads(&source));
        let before: Vec<_> = source
            .list_stories()
            .stories
            .into_iter()
            .map(|story| {
                let canonical = crate::project_story(&source, &story.story).unwrap();
                let checksum = crate::story_checksum(&source, &story.story).unwrap();
                (story.story, canonical, checksum)
            })
            .collect();
        let parsed = EditingDoc::new(75380);
        seed_parsed_docx_with(&parsed, parse_docx_for_edit(&bytes).unwrap(), None).unwrap();
        let saved = save_authored_shapes(&source, &bytes);
        assert_eq!(save_authored_shapes(&parsed, &bytes), saved);
        assert_eq!(save_authored_shapes(&peer, &bytes), saved);
        {
            let mut txn = source.yrs_doc().transact_mut();
            txn.get_map(crate::shape_styles::SHAPE_STYLES)
                .unwrap()
                .remove(&mut txn, "resolver");
        }
        assert!(source.shape_style_resolver().is_none());
        for (story, canonical, checksum) in before {
            assert_eq!(crate::project_story(&source, &story).unwrap(), canonical);
            assert_eq!(crate::story_checksum(&source, &story).unwrap(), checksum);
        }
        assert_eq!(payloads(&source), payloads(&peer));
        assert_eq!(save_authored_shapes(&source, &bytes), saved);
        let without = EditingDoc::new(75377);
        let state = source.encode_state_as_update_v1();
        let prepared = without
            .prepare_peer_bootstrap(
                &state,
                &source.encode_peer_metadata().unwrap(),
                Some(PackageBytes::from(bytes.as_slice())),
            )
            .unwrap();
        without.install_peer_bootstrap(prepared, 0).unwrap();
        without.load_state_v1(&state).unwrap();
        assert!(without.shape_style_resolver().is_none());
        assert_eq!(save_authored_shapes(&without, &bytes), saved);
        let env = crate::bridge::RenderEnv::default();
        assert_eq!(
            crate::bridge::yrs_doc_to_layout_blocks(&without, "body", &env).unwrap(),
            crate::bridge::yrs_doc_to_layout_blocks(&source, "body", &env).unwrap()
        );
    }

    #[test]
    fn native_open_captures_the_seed_baseline_after_styles_and_map_edits_preserve_saved_bytes() {
        let bytes = package();
        let session =
            crate::session::EditSessionCore::new(75381, crate::session::Host::deterministic());
        session
            .open_docx_retaining(&bytes, true, None, None)
            .unwrap();
        let doc = session.engine.doc();
        assert!(doc.shape_style_resolver().is_some());
        assert!(doc.unchanged_since_seeded());
        let saved = save_authored_shapes(doc, &bytes);
        let mut styles =
            serde_json::to_value(doc.shape_style_resolver().unwrap().as_ref()).unwrap();
        styles["doc_defaults"]["rPr"]["fontSize"] = json!(44);
        {
            let mut txn = doc.yrs_doc().transact_mut();
            txn.get_map(crate::shape_styles::SHAPE_STYLES)
                .unwrap()
                .insert(&mut txn, "resolver", styles.to_string());
        }
        assert!(!doc.unchanged_since_seeded());
        assert_eq!(save_authored_shapes(doc, &bytes), saved);
        {
            let mut txn = doc.yrs_doc().transact_mut();
            txn.get_map(crate::shape_styles::SHAPE_STYLES)
                .unwrap()
                .remove(&mut txn, "resolver");
        }
        assert_eq!(save_authored_shapes(doc, &bytes), saved);
    }

    fn with_different_styles(bytes: &[u8]) -> Vec<u8> {
        let mut parts = ooxml_opc::unzip_parts(bytes).unwrap();
        for (name, bytes) in &mut parts {
            if name == "word/styles.xml" {
                *bytes = String::from_utf8(bytes.clone())
                    .unwrap()
                    .replace("Courier New", "Verdana")
                    .replace("w:val=\"30\"", "w:val=\"42\"")
                    .into_bytes();
            }
        }
        ooxml_opc::rezip_parts(&parts).unwrap()
    }

    #[test]
    fn reopening_preserves_shared_styles_with_different_styles_or_without_boxes() {
        let a = package();
        let b = with_different_styles(&a);
        let no_boxes =
            fixture::Package::new("<w:p><w:r><w:t>Direct body</w:t></w:r></w:p>").bytes();
        let session =
            crate::session::EditSessionCore::new(75383, crate::session::Host::deterministic());
        session
            .open_docx_retaining(&a, true, Some("shape-reopen"), None)
            .unwrap();
        let doc = session.engine.doc();
        let state = doc.encode_state_as_update_v1();
        let env = crate::bridge::RenderEnv::default();
        let lowering: Vec<_> = doc
            .list_stories()
            .stories
            .into_iter()
            .map(|story| {
                let blocks =
                    crate::bridge::yrs_doc_to_layout_blocks(doc, &story.story, &env).unwrap();
                (story.story, blocks)
            })
            .collect();
        for bytes in [&b, &no_boxes] {
            session
                .open_docx_retaining(bytes, false, Some("shape-reopen"), None)
                .unwrap();
            assert_eq!(doc.encode_state_as_update_v1(), state);
            for (story, blocks) in &lowering {
                assert_eq!(
                    &crate::bridge::yrs_doc_to_layout_blocks(doc, story, &env).unwrap(),
                    blocks
                );
            }
        }
    }

    #[test]
    fn source_attachment_order_preserves_shared_styles_for_matching_and_different_packages() {
        let a = package();
        let b = with_different_styles(&a);
        let seeded = EditingDoc::new(75382);
        seed_from_docx(&seeded, &a).unwrap();
        let state = seeded.encode_state_as_update_v1();
        let env = crate::bridge::RenderEnv::default();
        let different = EditingDoc::new(75384);
        seed_from_docx(&different, &b).unwrap();
        assert_ne!(
            crate::bridge::yrs_doc_to_layout_blocks(&seeded, "body", &env).unwrap(),
            crate::bridge::yrs_doc_to_layout_blocks(&different, "body", &env).unwrap()
        );
        for bytes in [&a, &b] {
            let source_first =
                crate::session::EditSessionCore::new(75387, crate::session::Host::deterministic());
            source_first
                .open_docx_retaining(bytes, false, None, None)
                .unwrap();
            source_first.load(&state).unwrap();
            let state_first =
                crate::session::EditSessionCore::new(75388, crate::session::Host::deterministic());
            state_first.load(&state).unwrap();
            state_first
                .open_docx_retaining(bytes, false, None, None)
                .unwrap();
            assert_eq!(source_first.engine.doc().encode_state_as_update_v1(), state);
            assert_eq!(
                source_first.engine.doc().encode_state_as_update_v1(),
                state_first.engine.doc().encode_state_as_update_v1()
            );
            for story in seeded.list_stories().stories {
                let expected =
                    crate::bridge::yrs_doc_to_layout_blocks(&seeded, &story.story, &env).unwrap();
                assert_eq!(
                    crate::bridge::yrs_doc_to_layout_blocks(
                        source_first.engine.doc(),
                        &story.story,
                        &env
                    )
                    .unwrap(),
                    expected
                );
                assert_eq!(
                    crate::bridge::yrs_doc_to_layout_blocks(
                        state_first.engine.doc(),
                        &story.story,
                        &env
                    )
                    .unwrap(),
                    expected
                );
            }
        }
    }

    #[test]
    fn invalid_and_oversized_shared_entries_render_like_the_missing_entry() {
        let doc = EditingDoc::new(75385);
        seed_from_docx(&doc, &package()).unwrap();
        let styles = serde_json::to_string(doc.shape_style_resolver().unwrap().as_ref()).unwrap();
        {
            let mut txn = doc.yrs_doc().transact_mut();
            txn.get_map(crate::shape_styles::SHAPE_STYLES)
                .unwrap()
                .remove(&mut txn, "resolver");
        }
        let env = crate::bridge::RenderEnv::default();
        let direct = crate::bridge::yrs_doc_to_layout_blocks(&doc, "body", &env).unwrap();
        for json in [
            "{".to_owned(),
            "{}".to_owned(),
            format!(
                "{}{}",
                " ".repeat(docx_parse::ParseLimits::default().max_attribute_bytes),
                styles
            ),
        ] {
            {
                let mut txn = doc.yrs_doc().transact_mut();
                txn.get_map(crate::shape_styles::SHAPE_STYLES)
                    .unwrap()
                    .insert(&mut txn, "resolver", json);
            }
            assert!(doc.shape_style_resolver().is_none());
            assert_eq!(
                crate::bridge::yrs_doc_to_layout_blocks(&doc, "body", &env).unwrap(),
                direct
            );
        }
    }
}
