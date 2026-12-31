//! Read-only structured export of DOCX content: ordered stories of typed blocks and inlines, each
//! carrying the location it was read from, plus diagnostics for everything the export omits or
//! cannot represent. [`markdown`] renders the same content as Markdown.
//!
//! One walker reads every source: a live session ([`EditingDoc::export_structured`]), DOCX bytes
//! ([`export_docx_structured`]) and a parsed package ([`export_package_structured`], which the
//! native facade uses for its current model). Bytes and packages seed a private session, so all
//! three read the same editing stream and retained package context.

mod forms;
mod markdown;
pub(crate) mod pages;
pub(crate) mod source;
pub(crate) mod symbols;
mod walk;

pub(crate) use walk::header_footer_index;

use std::collections::{HashMap, HashSet};
use std::fmt;

use serde::de::Error as _;
use serde::{Deserialize, Deserializer, Serialize};

use crate::EditingDoc;
use crate::batch::DocumentVersion;
use crate::seed::BodyEnd;

pub use crate::read_types::{
    Anchor, ControlMetadata, HeadingInfo, OutlineSource, StorySelection, UnlocatedReason,
};
pub use markdown::{PageAnnotations, render_docx_markdown, render_docx_markdown_with_pages};
pub use pages::{
    AtomCoverage, DEFAULT_MAX_FRAGMENTS, DocxLayoutMap, DocxPagedStructuredContent,
    DocxSnapshotLayoutMap, ExportPage, FragmentGeometry, FragmentRow, FragmentSlice,
    GeometryOrigin, GeometryRect, GeometryUnit, LayoutProvenance, LayoutRevisionView,
    MAX_FRAGMENTS_LIMIT, NotePlacement, NumberingStatus, OccurrenceRegion, PAGE_MAP_SCHEMA_VERSION,
    PageDiagnostic, PageDiagnosticCode, PageExportOptions, PageFragment, PageMarkdownOptions,
    PageSize, SnapshotLayoutProvenance, StoryOccurrence, export_fingerprint,
};

/// The only structured-content schema version this crate reads and writes.
pub const SCHEMA_VERSION: u8 = 1;
/// Blocks an export returns when the options name no limit.
pub const DEFAULT_MAX_BLOCKS: u32 = 10_000;
/// Serialized bytes an export or rendering returns when the options name no limit.
pub const DEFAULT_MAX_BYTES: u32 = 8_388_608;
/// Room for what an export writes before the body, so that a body is not parsed in part when its
/// comments then need all of it.
const NOTES_BYTES: usize = 1 << 16;
/// The largest block limit an export accepts.
pub const MAX_BLOCKS_LIMIT: u32 = 1_000_000;
/// The largest byte limit an export or rendering accepts.
pub const MAX_BYTES_LIMIT: u32 = 67_108_864;
/// The smallest byte limit an export or rendering accepts: room for the envelope and one
/// truncation diagnostic.
pub const MIN_BYTES_LIMIT: u32 = 1_024;

/// Which revision projection an export shows.
#[derive(Clone, Copy, Debug, Deserialize, Eq, Hash, PartialEq, Serialize)]
#[serde(rename_all = "camelCase")]
pub enum RevisionView {
    /// Pending insertions included, pending deletions excluded.
    Accepted,
    /// Pending deletions included, pending insertions excluded.
    Original,
    /// Both, each inline carrying its revision attribution.
    Markup,
}

/// Whether anchors resolve against a live session version or only against the returned
/// snapshot.
#[derive(Clone, Copy, Debug, Deserialize, Eq, PartialEq, Serialize)]
#[serde(rename_all = "camelCase")]
pub enum AnchorScope {
    Session,
    Snapshot,
}

/// A structured export. Ids are deterministic export-tree paths, not document identities.
#[derive(Clone, Debug, Deserialize, PartialEq, Serialize)]
#[serde(rename_all = "camelCase")]
pub struct DocxStructuredContent {
    #[serde(deserialize_with = "schema_version")]
    pub schema_version: u8,
    pub revision_view: RevisionView,
    pub anchor_scope: AnchorScope,
    pub included_stories: Vec<StorySelection>,
    pub include_formatting: bool,
    pub stories: Vec<ExportStory>,
    pub diagnostics: Vec<Diagnostic>,
    pub truncated: bool,
}

fn schema_version<'de, D: Deserializer<'de>>(deserializer: D) -> Result<u8, D::Error> {
    let version = u8::deserialize(deserializer)?;
    if version != SCHEMA_VERSION {
        return Err(D::Error::custom(format!(
            "structured content schema version {version} is not supported; expected {SCHEMA_VERSION}"
        )));
    }
    Ok(version)
}

#[derive(Clone, Copy, Debug, Deserialize, Eq, PartialEq, Serialize)]
#[serde(rename_all = "camelCase")]
pub enum StoryKind {
    Body,
    Header,
    Footer,
    Footnote,
    Endnote,
    Comment,
}

/// One exported story. Table cells and block controls are nested inside the blocks that own
/// them, never exported as stories of their own.
#[derive(Clone, Debug, Deserialize, PartialEq, Serialize)]
#[serde(rename_all = "camelCase")]
pub struct ExportStory {
    pub story: String,
    pub kind: StoryKind,
    pub part: Option<String>,
    pub note_id: Option<String>,
    pub comment: Option<CommentMetadata>,
    /// The sections that reference a header or footer part, with the reference's variant.
    pub uses: Vec<StoryUse>,
    pub blocks: Vec<Block>,
}

#[derive(Clone, Debug, Deserialize, Eq, PartialEq, Serialize)]
#[serde(rename_all = "camelCase")]
pub struct StoryUse {
    pub section_index: u32,
    pub variant: HeaderFooterVariant,
}

#[derive(Clone, Copy, Debug, Deserialize, Eq, PartialEq, Serialize)]
#[serde(rename_all = "camelCase")]
pub enum HeaderFooterVariant {
    Default,
    First,
    Even,
}

/// A comment's metadata; `anchors` are the ranges it annotates.
#[derive(Clone, Debug, Deserialize, Eq, PartialEq, Serialize)]
#[serde(rename_all = "camelCase")]
pub struct CommentMetadata {
    pub id: String,
    pub author: Option<String>,
    pub date: Option<String>,
    pub parent_id: Option<String>,
    pub resolved: bool,
    pub anchors: Vec<Anchor>,
}

#[derive(Clone, Debug, Deserialize, PartialEq, Serialize)]
#[serde(rename_all = "camelCase")]
pub struct Block {
    pub id: String,
    pub anchor: Anchor,
    #[serde(flatten)]
    pub content: BlockKind,
}

#[derive(Clone, Debug, Deserialize, PartialEq, Serialize)]
#[serde(
    tag = "kind",
    rename_all = "camelCase",
    rename_all_fields = "camelCase"
)]
pub enum BlockKind {
    Paragraph {
        paragraph: ParagraphData,
    },
    Heading {
        paragraph: ParagraphData,
        heading: HeadingInfo,
    },
    /// A numbered heading is a list item with a heading.
    ListItem {
        paragraph: ParagraphData,
        list: ListInfo,
        heading: Option<HeadingInfo>,
    },
    Table {
        table: TableData,
    },
    ContentControl {
        control: ControlMetadata,
        story: Option<String>,
        blocks: Vec<Block>,
    },
    /// The break that starts section `section_index`, typed by that section's start.
    SectionBreak {
        section_index: u32,
        break_type: SectionBreakType,
    },
    /// A page or column break between blocks.
    Break {
        break_type: BreakType,
    },
    Unsupported {
        element: String,
    },
}

#[derive(Clone, Debug, Deserialize, PartialEq, Serialize)]
#[serde(rename_all = "camelCase")]
pub struct ParagraphData {
    pub style_id: Option<String>,
    pub inlines: Vec<Inline>,
}

/// A list paragraph's numbering. `format` is the OOXML numbering format; `marker` is the
/// rendered marker, `None` when it could not be resolved and `Some("")` when it is empty.
#[derive(Clone, Debug, Deserialize, Eq, PartialEq, Serialize)]
#[serde(rename_all = "camelCase")]
pub struct ListInfo {
    pub num_id: String,
    pub abstract_num_id: Option<String>,
    pub level: u8,
    pub format: String,
    pub marker: Option<String>,
    pub suffix: MarkerSuffix,
    pub marker_hidden: bool,
}

#[derive(Clone, Copy, Debug, Deserialize, Eq, PartialEq, Serialize)]
#[serde(rename_all = "camelCase")]
pub enum MarkerSuffix {
    Tab,
    Space,
    Nothing,
}

/// A table on its zero-based grid. Every covered grid position of a row appears once: as a cell
/// that owns content, or as a vertical-merge continuation (`row_span: 0`) naming its origin.
#[derive(Clone, Debug, Deserialize, PartialEq, Serialize)]
#[serde(rename_all = "camelCase")]
pub struct TableData {
    pub grid_columns: u32,
    pub rows: Vec<TableRow>,
}

#[derive(Clone, Debug, Deserialize, PartialEq, Serialize)]
#[serde(rename_all = "camelCase")]
pub struct TableRow {
    pub header: bool,
    pub grid_before: u32,
    pub grid_after: u32,
    pub cells: Vec<TableCell>,
}

/// Bytes saved at each row border by clipping spans to the visible rows.
fn span_savings(rows: &[TableRow], second_row_bytes: usize) -> impl Iterator<Item = usize> {
    let mut due = vec![0usize; rows.len()];
    let mut saved = 0;
    rows.iter().enumerate().map(move |(index, row)| {
        saved -= due[index];
        for cell in row.cells.iter().filter(|cell| cell.row_span > 1) {
            let mut defer = |span: u32, bytes: usize| {
                saved += bytes;
                if let Some(cost) = due.get_mut(index.saturating_add(span as usize - 1)) {
                    *cost += bytes;
                }
            };
            defer(2, second_row_bytes);
            for power in 1..=cell.row_span.ilog10() {
                defer(10u32.pow(power), 1);
            }
        }
        saved
    })
}

#[derive(Clone, Debug, Deserialize, PartialEq, Serialize)]
#[serde(rename_all = "camelCase")]
pub struct TableCell {
    pub anchor: Anchor,
    pub story: Option<String>,
    pub column: u32,
    pub grid_span: u32,
    pub row_span: u32,
    pub vertical_merge: VerticalMerge,
    pub merge_origin: Option<CellPosition>,
    pub blocks: Vec<Block>,
}

#[derive(Clone, Copy, Debug, Deserialize, Eq, PartialEq, Serialize)]
#[serde(rename_all = "camelCase")]
pub struct CellPosition {
    pub row: u32,
    pub column: u32,
}

#[derive(Clone, Copy, Debug, Deserialize, Eq, PartialEq, Serialize)]
#[serde(rename_all = "camelCase")]
pub enum VerticalMerge {
    None,
    Restart,
    Continue,
}

#[derive(Clone, Copy, Debug, Deserialize, Eq, PartialEq, Serialize)]
#[serde(rename_all = "camelCase")]
pub enum SectionBreakType {
    Continuous,
    NextPage,
    NextColumn,
    OddPage,
    EvenPage,
}

/// One inline. Text, tabs and atoms carry range anchors into the projected text of their
/// view: tabs are `\t`, every other atom one U+FFFC. Children of an atom (a control's content,
/// a field's cached result) carry the atom's own anchor.
#[derive(Clone, Debug, Deserialize, PartialEq, Serialize)]
#[serde(rename_all = "camelCase")]
pub struct Inline {
    pub id: String,
    pub anchor: Anchor,
    /// `None` when the export excludes formatting.
    pub marks: Option<Vec<FormattingMark>>,
    pub link: Option<Link>,
    /// Revision attribution; only the markup view carries any.
    pub revisions: Vec<Revision>,
    #[serde(flatten)]
    pub content: InlineKind,
}

#[derive(Clone, Debug, Deserialize, PartialEq, Serialize)]
#[serde(
    tag = "kind",
    rename_all = "camelCase",
    rename_all_fields = "camelCase"
)]
pub enum InlineKind {
    Text {
        text: String,
        /// The text as a reader sees it, present only where a symbol font changes it.
        #[serde(default, skip_serializing_if = "Option::is_none")]
        display_text: Option<String>,
    },
    Tab,
    Break {
        break_type: BreakType,
    },
    NoteReference {
        note_kind: NoteKind,
        note_id: String,
        story: Option<String>,
    },
    CommentReference {
        comment_id: String,
        story: Option<String>,
    },
    /// A field, exported with its cached result and never evaluated.
    Field {
        field_type: String,
        instruction: String,
        cached_result: CachedResult,
        dirty: bool,
        locked: bool,
    },
    Image {
        alt_text: Option<String>,
        relationship_id: Option<String>,
        part: Option<String>,
        external_target: Option<String>,
        #[serde(default)]
        drawing: Option<crate::DrawingProperties>,
    },
    ContentControl {
        control: ControlMetadata,
        inlines: Vec<Inline>,
    },
    /// An equation as LaTeX, `None` when it cannot be read, and its letters without structure.
    Equation {
        latex: Option<String>,
        text: String,
        /// On a line of its own.
        display: bool,
    },
    Unsupported {
        element: String,
        alt_text: Option<String>,
        #[serde(default)]
        drawing: Option<crate::DrawingProperties>,
    },
}

#[derive(Clone, Copy, Debug, Deserialize, Eq, PartialEq, Serialize)]
#[serde(rename_all = "camelCase")]
pub enum BreakType {
    Line,
    Page,
    Column,
}

#[derive(Clone, Copy, Debug, Deserialize, Eq, PartialEq, Serialize)]
#[serde(rename_all = "camelCase")]
pub enum NoteKind {
    Footnote,
    Endnote,
}

/// A field's cached result: absent, inline content, or the blocks it spans.
#[derive(Clone, Debug, Deserialize, PartialEq, Serialize)]
#[serde(tag = "kind", rename_all = "camelCase")]
pub enum CachedResult {
    Missing,
    Inline { inlines: Vec<Inline> },
    Blocks { blocks: Vec<Block> },
}

#[derive(Clone, Debug, Deserialize, Eq, PartialEq, Serialize)]
#[serde(rename_all = "camelCase")]
pub struct Link {
    pub href: String,
    pub title: Option<String>,
}

#[derive(Clone, Debug, Deserialize, Eq, PartialEq, Serialize)]
#[serde(tag = "kind", rename_all = "camelCase")]
pub enum FormattingMark {
    Bold,
    Italic,
    Underline { style: String },
    Strike,
    Subscript,
    Superscript,
    Hidden,
}

#[derive(Clone, Debug, Deserialize, Eq, PartialEq, Serialize)]
#[serde(rename_all = "camelCase")]
pub struct Revision {
    pub kind: RevisionKind,
    pub id: Option<String>,
    pub author: Option<String>,
    pub date: Option<String>,
}

#[derive(Clone, Copy, Debug, Deserialize, Eq, PartialEq, Serialize)]
#[serde(rename_all = "camelCase")]
pub enum RevisionKind {
    Insertion,
    Deletion,
    MoveFrom,
    MoveTo,
}

#[derive(Clone, Debug, Deserialize, Eq, PartialEq, Serialize)]
#[serde(rename_all = "camelCase")]
pub struct Diagnostic {
    pub code: DiagnosticCode,
    pub severity: Severity,
    pub anchor: Option<Anchor>,
    pub message: String,
}

#[derive(Clone, Copy, Debug, Deserialize, Eq, Ord, PartialEq, PartialOrd, Serialize)]
#[serde(rename_all = "camelCase")]
pub enum Severity {
    Info,
    Warning,
    Error,
}

#[derive(Clone, Copy, Debug, Deserialize, Eq, Hash, Ord, PartialEq, PartialOrd, Serialize)]
#[serde(rename_all = "kebab-case")]
pub enum DiagnosticCode {
    UnsupportedContent,
    UnsupportedRevision,
    UnsupportedNumbering,
    UnresolvedStyle,
    UnresolvedReference,
    ProvenanceUnavailable,
    AmbiguousIdentity,
    ImageDataOmitted,
    FieldCachedResult,
    MissingFieldResult,
    FormattingOmitted,
    StoriesOmitted,
    RevisionContentExcluded,
    MergeContinuationContentOmitted,
    LegacyControlValue,
    ParseWarning,
    Truncated,
    MarkdownLossy,
}

/// What to export. `stories` defaults to the body alone, `include_formatting` to true.
#[derive(Clone, Debug, Deserialize, Eq, PartialEq, Serialize)]
#[serde(rename_all = "camelCase", deny_unknown_fields)]
pub struct ExportOptions {
    pub revision_view: RevisionView,
    #[serde(default)]
    pub stories: Option<Vec<StorySelection>>,
    #[serde(default)]
    pub include_formatting: Option<bool>,
    #[serde(default)]
    pub max_blocks: Option<u32>,
    #[serde(default)]
    pub max_bytes: Option<u32>,
}

impl ExportOptions {
    pub fn new(revision_view: RevisionView) -> Self {
        Self {
            revision_view,
            stories: None,
            include_formatting: None,
            max_blocks: None,
            max_bytes: None,
        }
    }
}

#[derive(Clone, Debug, Default, Deserialize, Eq, PartialEq, Serialize)]
#[serde(rename_all = "camelCase", deny_unknown_fields)]
pub struct MarkdownOptions {
    #[serde(default)]
    pub max_bytes: Option<u32>,
    /// Defaults to true. False omits numbered markers and leaves `anchors` empty; neighbouring
    /// lists then alternate their signs (`-` and `*`, `1.` and `1)`).
    #[serde(default, skip_serializing_if = "Option::is_none")]
    pub block_markers: Option<bool>,
}

impl MarkdownOptions {
    fn for_export(&self, options: &ExportOptions) -> Self {
        Self {
            max_bytes: options.max_bytes.into_iter().chain(self.max_bytes).min(),
            block_markers: self.block_markers,
        }
    }
}

/// Markdown rendered from structured content. Each `<!-- docx-export:N -->` marker precedes the
/// block it names; `anchors` maps markers to source anchors. Markdown carries the text and block
/// structure.
#[derive(Clone, Debug, Deserialize, PartialEq, Serialize)]
#[serde(rename_all = "camelCase")]
pub struct MarkdownContent {
    pub markdown: String,
    pub anchors: Vec<MarkdownAnchor>,
    pub diagnostics: Vec<Diagnostic>,
    pub truncated: bool,
}

#[derive(Clone, Debug, Deserialize, Eq, PartialEq, Serialize)]
#[serde(rename_all = "camelCase")]
pub struct MarkdownAnchor {
    pub marker: String,
    pub anchor: Anchor,
}

/// Why an export was refused: options out of range (`InvalidOptions`) or above a hard maximum
/// (`LimitExceeded`), or a session with no document content to export (`Unsupported`).
/// Unsupported document content is diagnosed, never refused.
#[derive(Clone, Copy, Debug, Deserialize, Eq, PartialEq, Serialize)]
#[serde(rename_all = "kebab-case")]
pub enum ExportFailureCode {
    InvalidOptions,
    LimitExceeded,
    Unsupported,
    /// The document changed after the layout a paged export needs was computed.
    StaleDocument,
    /// The layout named or the fonts and options it was measured with changed.
    StaleLayout,
    /// No complete layout of the current document is retained.
    LayoutUnavailable,
    /// The revision view reflows differently from the markup the pages show.
    UnsupportedRevisionLayout,
    /// Note placement did not settle.
    LayoutNotConverged,
}

/// Why an export was refused, as data. `target` is the anchor the refusal concerns, if any.
#[derive(Clone, Debug, Deserialize, Eq, PartialEq, Serialize)]
#[serde(rename_all = "camelCase")]
pub struct ExportFailure {
    pub code: ExportFailureCode,
    pub target: Option<Box<Anchor>>,
    pub message: String,
}

impl fmt::Display for ExportFailure {
    fn fmt(&self, f: &mut fmt::Formatter<'_>) -> fmt::Result {
        let code = match self.code {
            ExportFailureCode::InvalidOptions => "invalid-options",
            ExportFailureCode::LimitExceeded => "limit-exceeded",
            ExportFailureCode::Unsupported => "unsupported",
            ExportFailureCode::StaleDocument => "stale-document",
            ExportFailureCode::StaleLayout => "stale-layout",
            ExportFailureCode::LayoutUnavailable => "layout-unavailable",
            ExportFailureCode::UnsupportedRevisionLayout => "unsupported-revision-layout",
            ExportFailureCode::LayoutNotConverged => "layout-not-converged",
        };
        write!(f, "{code}: {}", self.message)
    }
}

impl std::error::Error for ExportFailure {}

/// A session export refusal; the document is at `version`.
#[derive(Clone, Debug, Deserialize, Eq, PartialEq, Serialize)]
#[serde(rename_all = "camelCase")]
pub struct ExportRefusal {
    pub version: DocumentVersion,
    pub failure: ExportFailure,
}

/// Content read from a session together with the version it was read at.
#[derive(Clone, Debug, Deserialize, PartialEq, Serialize)]
#[serde(rename_all = "camelCase")]
pub struct ExportRead<T> {
    pub version: DocumentVersion,
    pub content: T,
}

/// Why a bytes or package export produced nothing.
#[derive(Clone, Debug, Eq, PartialEq)]
pub enum ExportError {
    /// The input is not a readable DOCX package.
    Parse(String),
    Refused(ExportFailure),
}

impl fmt::Display for ExportError {
    fn fmt(&self, f: &mut fmt::Formatter<'_>) -> fmt::Result {
        match self {
            Self::Parse(message) => f.write_str(message),
            Self::Refused(failure) => failure.fmt(f),
        }
    }
}

impl std::error::Error for ExportError {}

impl ExportError {
    pub(crate) fn parse(error: docx_parse::ParseError) -> Self {
        Self::Parse(error.to_string())
    }
}

impl From<ExportFailure> for ExportError {
    fn from(failure: ExportFailure) -> Self {
        Self::Refused(failure)
    }
}

/// Counts written bytes without keeping them.
struct Counter(usize);

impl std::io::Write for Counter {
    fn write(&mut self, bytes: &[u8]) -> std::io::Result<usize> {
        self.0 += bytes.len();
        Ok(bytes.len())
    }

    fn flush(&mut self) -> std::io::Result<()> {
        Ok(())
    }
}

/// The compact JSON size of `value`, measured without building the JSON.
pub(crate) fn json_len<T: Serialize + ?Sized>(value: &T) -> usize {
    let mut counter = Counter(0);
    serde_json::to_writer(&mut counter, value).map_or(0, |_| counter.0)
}

pub(crate) fn invalid_options(message: impl Into<String>) -> ExportFailure {
    ExportFailure {
        code: ExportFailureCode::InvalidOptions,
        target: None,
        message: message.into(),
    }
}

pub(crate) fn limit_exceeded(message: impl Into<String>) -> ExportFailure {
    ExportFailure {
        code: ExportFailureCode::LimitExceeded,
        target: None,
        message: message.into(),
    }
}

/// The OOXML element of an equation.
fn equation_element(display: bool) -> &'static str {
    if display { "m:oMathPara" } else { "m:oMath" }
}

/// Validates a byte limit shared by exports and renderings.
pub(crate) fn byte_limit(requested: Option<u32>) -> Result<usize, ExportFailure> {
    let limit = requested.unwrap_or(DEFAULT_MAX_BYTES);
    if limit < MIN_BYTES_LIMIT {
        return Err(invalid_options(format!(
            "maxBytes must be at least {MIN_BYTES_LIMIT}"
        )));
    }
    if limit > MAX_BYTES_LIMIT {
        return Err(limit_exceeded(format!(
            "maxBytes may be at most {MAX_BYTES_LIMIT}"
        )));
    }
    Ok(limit as usize)
}

/// Validates export options without exporting.
pub(crate) fn validate_options(options: &ExportOptions) -> Result<(), ExportFailure> {
    Resolved::new(options).map(|_| ())
}

/// Export options with their defaults applied and validated.
pub(crate) struct Resolved {
    pub view: RevisionView,
    pub markdown: bool,
    pub form_state: bool,
    pub stories: Vec<StorySelection>,
    pub include_formatting: bool,
    pub max_blocks: usize,
    pub max_bytes: usize,
    text_limit: Option<usize>,
}

impl Resolved {
    pub fn new(options: &ExportOptions) -> Result<Self, ExportFailure> {
        let mut stories = options
            .stories
            .clone()
            .unwrap_or_else(|| vec![StorySelection::Body]);
        if stories.is_empty() {
            return Err(invalid_options("stories must name at least one category"));
        }
        stories.sort_unstable();
        stories.dedup();
        let max_blocks = options.max_blocks.unwrap_or(DEFAULT_MAX_BLOCKS);
        if max_blocks == 0 {
            return Err(invalid_options("maxBlocks must be at least 1"));
        }
        if max_blocks > MAX_BLOCKS_LIMIT {
            return Err(limit_exceeded(format!(
                "maxBlocks may be at most {MAX_BLOCKS_LIMIT}"
            )));
        }
        Ok(Self {
            view: options.revision_view,
            markdown: false,
            form_state: false,
            stories,
            include_formatting: options.include_formatting.unwrap_or(true),
            max_blocks: max_blocks as usize,
            max_bytes: byte_limit(options.max_bytes)?,
            text_limit: None,
        })
    }

    fn for_markdown(
        options: &ExportOptions,
        markdown: &MarkdownOptions,
        omit_hidden: bool,
    ) -> Result<Self, ExportFailure> {
        let mut resolved = Self::new(options)?;
        byte_limit(markdown.max_bytes)?;
        resolved.markdown = omit_hidden;
        resolved.form_state = true;
        resolved.text_limit = Some(byte_limit(markdown.for_export(options).max_bytes)?);
        resolved.max_bytes = MAX_BYTES_LIMIT as usize;
        Ok(resolved)
    }

    /// How many blocks of the body to parse, one past the limit to end the export, and up to
    /// which size. An export that stops inside the body says nothing about what follows, but with
    /// comments it names each one of a body too large to locate it.
    fn leading_blocks(&self, parts: &[(String, Vec<u8>)]) -> Option<(usize, usize)> {
        let comments = |(path, _): &(String, _)| path.eq_ignore_ascii_case(source::COMMENTS_PART);
        let located =
            self.stories.contains(&StorySelection::Comments) && parts.iter().any(comments);
        let bytes = self.max_bytes.saturating_sub(NOTES_BYTES);
        let bytes = self.text_limit.unwrap_or(usize::MAX).min(bytes);
        let size = if located {
            walk::capacity(bytes)
        } else {
            usize::MAX
        };
        self.stories
            .contains(&StorySelection::Body)
            .then_some((self.max_blocks.saturating_add(1), size))
    }
}

type TextBoxes = HashMap<String, Vec<Vec<Block>>>;

pub(crate) struct Exported {
    pub(crate) structure: DocxStructuredContent,
    boxes: TextBoxes,
    /// Inlines with a symbol whose character is unknown, read for Markdown only.
    unknown_symbols: HashSet<String>,
    /// The export went past the part of the body it was given.
    past_end: bool,
}

impl Exported {
    fn markdown(
        &self,
        options: &ExportOptions,
        markdown: &MarkdownOptions,
        omit_hidden: bool,
    ) -> Result<MarkdownContent, ExportFailure> {
        let mut rendered = markdown::render(
            &self.structure,
            &markdown.for_export(options),
            Default::default(),
            omit_hidden,
            Some(self),
        )?;
        let own = self.structure.diagnostics.len();
        let cut = |note: &Diagnostic| note.code == DiagnosticCode::Truncated;
        if self.structure.truncated && rendered.diagnostics[own..].iter().any(cut) {
            // Both stopped; the Markdown stopped first, so only its note holds.
            rendered.diagnostics.remove(own - 1);
        }
        Ok(rendered)
    }
}

impl EditingDoc {
    /// Exports the committed state with the version it was read at. Anchors are scoped to that
    /// version. Nothing is mutated, minted or published.
    pub fn export_structured(
        &self,
        options: &ExportOptions,
    ) -> Result<ExportRead<DocxStructuredContent>, ExportRefusal> {
        self.export_structured_scoped(options, AnchorScope::Session)
    }

    /// [`EditingDoc::export_structured`] with anchors in `scope`.
    pub(crate) fn export_structured_scoped(
        &self,
        options: &ExportOptions,
        scope: AnchorScope,
    ) -> Result<ExportRead<DocxStructuredContent>, ExportRefusal> {
        let read = self.export_resolved(Resolved::new(options), scope)?;
        Ok(ExportRead {
            version: read.version,
            content: read.content.structure,
        })
    }

    fn export_resolved(
        &self,
        options: Result<Resolved, ExportFailure>,
        scope: AnchorScope,
    ) -> Result<ExportRead<Exported>, ExportRefusal> {
        let version = self.version();
        let refuse = |failure| ExportRefusal {
            version: version.clone(),
            failure,
        };
        let resolved = options.map_err(refuse)?;
        if !walk::has_stories(self) {
            return Err(refuse(ExportFailure {
                code: ExportFailureCode::Unsupported,
                target: None,
                message: "The session holds no document content to export.".to_owned(),
            }));
        }
        let content = walk::export(self, &resolved, scope, None);
        Ok(ExportRead { version, content })
    }

    /// [`EditingDoc::export_structured`] rendered as Markdown from that one read.
    /// Text hidden in Word is left out until the document is first changed; after that it is
    /// printed.
    /// Only direct Markdown export includes the text of text boxes and the state
    /// of empty checkbox and drop-down fields and empty checkbox controls.
    pub fn export_markdown(
        &self,
        options: &ExportOptions,
    ) -> Result<ExportRead<MarkdownContent>, ExportRefusal> {
        self.export_markdown_with_options(options, &MarkdownOptions::default())
    }

    /// [`EditingDoc::export_markdown`] with Markdown options. The smaller `max_bytes` applies.
    pub fn export_markdown_with_options(
        &self,
        options: &ExportOptions,
        markdown: &MarkdownOptions,
    ) -> Result<ExportRead<MarkdownContent>, ExportRefusal> {
        let omit_hidden = self.unchanged_since_seeded();
        let read = self.export_resolved(
            Resolved::for_markdown(options, markdown, omit_hidden),
            AnchorScope::Session,
        )?;
        let rendered = read
            .content
            .markdown(options, markdown, omit_hidden)
            .map_err(|failure| ExportRefusal {
                version: read.version.clone(),
                failure,
            })?;
        Ok(ExportRead {
            version: read.version,
            content: rendered,
        })
    }
}

/// Exports DOCX bytes as a snapshot: anchors address the returned content only.
pub fn export_docx_structured(
    bytes: &[u8],
    options: &ExportOptions,
) -> Result<DocxStructuredContent, ExportError> {
    with_exported_docx(bytes, Resolved::new(options), |result| {
        result.map(|doc| doc.structure)
    })
}

/// [`export_docx_structured`] rendered as Markdown.
/// Only direct Markdown export includes the text of text boxes and the state
/// of empty checkbox and drop-down fields and empty checkbox controls.
pub fn export_docx_markdown(
    bytes: &[u8],
    options: &ExportOptions,
) -> Result<MarkdownContent, ExportError> {
    export_docx_markdown_with_options(bytes, options, &MarkdownOptions::default())
}

/// [`export_docx_markdown`] with Markdown options. The smaller `max_bytes` applies.
pub fn export_docx_markdown_with_options(
    bytes: &[u8],
    options: &ExportOptions,
    markdown: &MarkdownOptions,
) -> Result<MarkdownContent, ExportError> {
    let resolved = Resolved::for_markdown(options, markdown, true);
    with_exported_docx(bytes, resolved, |content| {
        Ok(content?.markdown(options, markdown, true)?)
    })
}

pub(crate) fn with_exported_docx<T>(
    bytes: &[u8],
    options: Result<Resolved, ExportFailure>,
    mut finish: impl FnOnce(Result<Exported, ExportError>) -> T,
) -> T {
    let resolved = match options {
        Ok(resolved) => resolved,
        Err(error) => return finish(Err(error.into())),
    };
    let mut whole = false;
    loop {
        let parsed = crate::seed::parse_docx_leading_blocks(bytes, |parts| {
            resolved.leading_blocks(parts).filter(|_| !whole)
        });
        let (envelope, parts, depth, end) = match parsed {
            Ok(parsed) => parsed,
            Err(error) => return finish(Err(ExportError::parse(error))),
        };
        let finished = docx_parse::nesting::with_nesting_stack(depth, || {
            let exported = snapshot(envelope, Some(&parts), &resolved, end.as_ref());
            if matches!(&exported, Ok(exported) if exported.past_end) {
                return Err(finish);
            }
            Ok(finish(exported))
        });
        match finished {
            Ok(finished) => return finished,
            Err(unused) => (finish, whole) = (unused, true),
        }
    }
}

/// Exports a parsed package as a snapshot, reading its current content. `parts` are the inflated
/// parts of the DOCX it was parsed from; provenance that no longer matches them is diagnosed.
pub fn export_package_structured(
    envelope: docx_parse::S9WireEnvelope,
    parts: &[(String, Vec<u8>)],
    options: &ExportOptions,
) -> Result<DocxStructuredContent, ExportError> {
    package_snapshot(envelope, parts, Resolved::new(options)?).map(|doc| doc.structure)
}

/// Only direct Markdown export includes the text of text boxes and the state
/// of empty checkbox and drop-down fields and empty checkbox controls.
#[doc(hidden)]
pub fn export_package_markdown(
    envelope: docx_parse::S9WireEnvelope,
    parts: &[(String, Vec<u8>)],
    options: &ExportOptions,
    markdown: &MarkdownOptions,
) -> Result<MarkdownContent, ExportError> {
    let resolved = Resolved::for_markdown(options, markdown, true)?;
    let content = package_snapshot(envelope, parts, resolved)?;
    Ok(content.markdown(options, markdown, true)?)
}

fn package_snapshot(
    envelope: docx_parse::S9WireEnvelope,
    parts: &[(String, Vec<u8>)],
    resolved: Resolved,
) -> Result<Exported, ExportError> {
    let parts = source::SourceParts::new(parts.to_vec());
    snapshot(envelope, Some(&parts), &resolved, None)
}

/// The client id of the private sessions bytes and packages seed; exports never reveal it.
const SNAPSHOT_CLIENT_ID: u64 = 1;

/// `end` is where the body of an envelope that holds it in part ends.
fn snapshot(
    envelope: docx_parse::S9WireEnvelope,
    parts: Option<&source::SourceParts>,
    options: &Resolved,
    end: Option<&BodyEnd>,
) -> Result<Exported, ExportError> {
    let doc = EditingDoc::new(SNAPSHOT_CLIENT_ID);
    crate::seed::seed_parsed_docx_with(&doc, envelope, parts).map_err(ExportError::Parse)?;
    Ok(walk::export(&doc, options, AnchorScope::Snapshot, end))
}
