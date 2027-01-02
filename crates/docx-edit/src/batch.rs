//! Version-checked, all-or-nothing host edit batches.
//!
//! A batch resolves every step against one captured state, returns policy failures as data,
//! executes the resulting plan on a private fork that allocates identities as this replica would,
//! rehearses the fork's update against an untouched copy of the base, and adopts it as one
//! transaction.

use std::borrow::Cow;
use std::collections::{BTreeSet, HashMap};
use std::fmt;
use std::sync::atomic::{AtomicU32, AtomicU64, Ordering};

use crate::reading_order::StoryText as _;
use serde::de::Error as _;
use serde::{Deserialize, Deserializer, Serialize};
use serde_json::Value;
use yrs::updates::decoder::Decode;
use yrs::{Any, Map, Out, ReadTxn, StateVector, Transact, TransactionMut, Update};

use crate::content_controls::{
    ContentControlSelector, ControlRecord, ControlValue, Inventory, Site, ValueUnavailable,
    checkbox_state, content_items, item_stamped, lock_state,
};
use crate::ops::content_control::{
    ControlFill, ParagraphFill, TextRefusal, fill_text, formatting, inline_content, property_patch,
    unsupported_char,
};
use crate::ops::paragraph::{ParagraphRecord, StylePlan, plan_paragraph_style};
use crate::ops::text::{OverlayRun, RichRun, edit_text, validate_text, xml_character};
use crate::ops::utf16_len;
use crate::read_types::Anchor;
use crate::seed::{Restoration, SourceMetadata, is_closed_pageref};
use crate::target::{
    AtomKind, EditTextView, ParagraphTarget, ParagraphView, SearchScope, Selection, StoryView,
    TextRange, TextTarget, Views, comment_spans, field_result_blocks,
};
use crate::{
    EditCtx, EditError, EditResult, EditingDoc, FormatPolicy, Position, SegmentContent, StoryRange,
    StorySegment, UndoSession, deterministic, story_ref,
};

const MAX_STEPS: usize = 128;
const MAX_INSERTED_UNITS: usize = 1_048_576;
const MAX_INSERTED_PARAGRAPHS: usize = 1_024;
const MAX_STAGING_BYTES: usize = 256 * 1024 * 1024;
/// As many places as a search returns.
const MAX_PLACES: usize = 10_000;
/// Transaction origin of batches that stay out of local undo history.
pub(crate) const HOST_ORIGIN: &str = "host";

/// An opaque, session-scoped optimistic-concurrency token. Compare for equality only.
#[derive(Clone, Debug, Deserialize, Eq, Hash, PartialEq, Serialize)]
#[serde(transparent)]
pub struct DocumentVersion(String);

impl DocumentVersion {
    pub fn as_str(&self) -> &str {
        &self.0
    }
}

impl From<String> for DocumentVersion {
    fn from(token: String) -> Self {
        Self(token)
    }
}

impl From<&str> for DocumentVersion {
    fn from(token: &str) -> Self {
        Self(token.to_owned())
    }
}

impl fmt::Display for DocumentVersion {
    fn fmt(&self, f: &mut fmt::Formatter<'_>) -> fmt::Result {
        f.write_str(&self.0)
    }
}

pub(crate) fn version_token(nonce: u64, epoch: u64) -> DocumentVersion {
    DocumentVersion(format!("{nonce:016x}-{epoch}"))
}

pub(crate) struct HostEditGuard<'a>(&'a AtomicU32);

impl<'a> HostEditGuard<'a> {
    pub(crate) fn new(depth: &'a AtomicU32) -> Self {
        depth.fetch_add(1, Ordering::Relaxed);
        Self(depth)
    }
}

impl Drop for HostEditGuard<'_> {
    fn drop(&mut self) {
        self.0.fetch_sub(1, Ordering::Relaxed);
    }
}

static NONCE_SEQUENCE: AtomicU64 = AtomicU64::new(0);

fn clock_entropy() -> u64 {
    #[cfg(not(all(target_family = "wasm", target_os = "unknown")))]
    {
        std::time::SystemTime::now()
            .duration_since(std::time::UNIX_EPOCH)
            .map(|elapsed| elapsed.as_nanos() as u64)
            .unwrap_or_default()
    }
    #[cfg(all(target_family = "wasm", target_os = "unknown"))]
    {
        0
    }
}

pub(crate) fn splitmix64(mut value: u64) -> u64 {
    value = value.wrapping_add(0x9e37_79b9_7f4a_7c15);
    value = (value ^ (value >> 30)).wrapping_mul(0xbf58_476d_1ce4_e5b9);
    value = (value ^ (value >> 27)).wrapping_mul(0x94d0_49bb_1331_11eb);
    value ^ (value >> 31)
}

pub(crate) fn mint_nonce(client_id: u64, entropy: u64) -> u64 {
    let sequence = NONCE_SEQUENCE.fetch_add(1, Ordering::Relaxed);
    mix_nonce(client_id, sequence, entropy, clock_entropy())
}

pub(crate) fn mix_nonce(client_id: u64, sequence: u64, entropy: u64, clock: u64) -> u64 {
    splitmix64(
        splitmix64(sequence ^ client_id.rotate_left(32)) ^ splitmix64(entropy) ^ splitmix64(clock),
    )
}

/// Numbered-style paragraph inserts require a non-Agent source.
#[derive(Clone, Copy, Debug, Default, Deserialize, Eq, PartialEq, Serialize)]
#[serde(rename_all = "camelCase")]
pub enum EditSource {
    #[default]
    Host,
    Agent,
}

/// How an applied batch enters local undo history.
#[derive(Clone, Copy, Debug, Default, Deserialize, Eq, PartialEq, Serialize)]
#[serde(rename_all = "camelCase")]
pub enum EditHistory {
    /// Exactly one undo step, whatever the capture mode.
    #[default]
    Separate,
    /// Outside undo history; existing undo and redo entries stay.
    None,
}

/// Which end of a target an insertion goes to.
#[derive(Clone, Copy, Debug, Deserialize, Eq, PartialEq, Serialize)]
#[serde(rename_all = "camelCase")]
pub enum TargetEdge {
    Start,
    End,
}

/// Refuses a step unless its target currently reads exactly `text` (accepted view for
/// paragraph steps, the target's own view for text steps).
#[derive(Clone, Debug, Deserialize, Eq, PartialEq, Serialize)]
#[serde(rename_all = "camelCase", deny_unknown_fields)]
pub struct EditGuard {
    pub text: String,
}

/// Records a text step as a tracked change by `author` at the host-supplied `date`.
#[derive(Clone, Debug, Deserialize, Eq, PartialEq, Serialize)]
#[serde(rename_all = "camelCase", deny_unknown_fields)]
pub struct EditSuggestion {
    pub author: String,
    pub date: String,
}

/// One run of inserted text: the formatting plain text gets at the same place, with `marks`
/// written over it.
#[derive(Clone, Debug, Deserialize, Eq, PartialEq, Serialize)]
#[serde(rename_all = "camelCase", deny_unknown_fields)]
pub struct TextRun {
    pub text: String,
    #[serde(default, skip_serializing_if = "Option::is_none")]
    pub marks: Option<serde_json::Map<String, Value>>,
}

/// One new paragraph; without `style_id` it takes the anchor paragraph's style. It carries
/// exactly one of `text` and `runs`.
#[derive(Clone, Debug, Eq, PartialEq, Serialize)]
#[serde(rename_all = "camelCase")]
pub struct ParagraphInput {
    #[serde(default)]
    pub text: String,
    #[serde(default, skip_serializing_if = "Option::is_none")]
    pub runs: Option<Vec<TextRun>>,
    #[serde(default, skip_serializing_if = "Option::is_none")]
    pub style_id: Option<String>,
}

#[derive(Clone, Debug, Eq, PartialEq, Serialize)]
#[serde(tag = "op", rename_all = "camelCase", rename_all_fields = "camelCase")]
#[non_exhaustive]
pub enum EditOperation {
    /// Carries exactly one of `text` and `runs`.
    InsertText {
        target: TextTarget,
        at: TargetEdge,
        #[serde(default)]
        text: String,
        #[serde(default, skip_serializing_if = "Option::is_none")]
        runs: Option<Vec<TextRun>>,
    },
    /// Carries exactly one of `text` and `runs`.
    ReplaceText {
        target: TextTarget,
        #[serde(default)]
        text: String,
        #[serde(default, skip_serializing_if = "Option::is_none")]
        runs: Option<Vec<TextRun>>,
    },
    DeleteText {
        target: TextTarget,
    },
    InsertParagraphs {
        target: ParagraphTarget,
        at: TargetEdge,
        paragraphs: Vec<ParagraphInput>,
    },
    /// Deletes the inclusive, contiguous span of complete paragraphs.
    DeleteParagraphs {
        story: String,
        first_para_id: String,
        last_para_id: String,
    },
    /// Applies a paragraph style defined in the document, with its paragraph and run effects.
    SetParagraphStyle {
        target: ParagraphTarget,
        style_id: String,
    },
    InsertPageBreakAfter {
        target: ParagraphTarget,
    },
    InsertSectionBreakAfter {
        target: ParagraphTarget,
        kind: String,
    },
    SetSectionProperties {
        section: String,
        properties: Value,
    },
    /// Replaces the content of a plain- or rich-text content control with plain text and clears
    /// its placeholder state. LF is a line break, or a paragraph break in a rich-text block
    /// control.
    SetContentControlText {
        target: ContentControlSelector,
        text: String,
    },
    /// Ticks or clears a `w14:checkbox` content control: its `w14:checked` state and its glyph,
    /// which takes the matching `w14:checkedState` or `w14:uncheckedState` character and font.
    SetCheckbox {
        target: ContentControlSelector,
        checked: bool,
    },
    /// Returns the `clear` marks to what the styles give, then writes the `set` marks, over a
    /// non-empty range of one paragraph.
    FormatText {
        target: TextTarget,
        #[serde(default, skip_serializing_if = "Option::is_none")]
        set: Option<serde_json::Map<String, Value>>,
        #[serde(default, skip_serializing_if = "Option::is_none")]
        clear: Option<Value>,
        #[serde(default)]
        on_unsupported: OnUnsupported,
    },
}

/// What a `formatText` step does with a paragraph whose rewrite would lose content.
#[derive(Clone, Copy, Debug, Default, Deserialize, Eq, PartialEq, Serialize)]
#[serde(rename_all = "camelCase")]
pub enum OnUnsupported {
    /// Refuse the step.
    #[default]
    Refuse,
    /// Leave the paragraph as it is and list it in the receipt.
    Skip,
}

/// A paragraph a step left as it is, and why.
#[derive(Clone, Debug, Deserialize, Eq, PartialEq, Serialize)]
#[serde(rename_all = "camelCase")]
pub struct SkippedParagraph {
    pub para_id: String,
    pub reason: String,
}

/// One batch step; on the wire the operation's fields sit beside `expect` and `suggest`.
#[derive(Clone, Debug, Eq, PartialEq)]
pub struct EditStep {
    pub operation: EditOperation,
    pub expect: Option<EditGuard>,
    pub suggest: Option<EditSuggestion>,
}

impl EditStep {
    pub fn new(operation: EditOperation) -> Self {
        Self {
            operation,
            expect: None,
            suggest: None,
        }
    }
}

impl<'de> Deserialize<'de> for EditStep {
    fn deserialize<D: Deserializer<'de>>(deserializer: D) -> Result<Self, D::Error> {
        let mut value = Value::deserialize(deserializer)?;
        let object = value
            .as_object_mut()
            .ok_or_else(|| D::Error::custom("an edit step must be an object"))?;
        let expect = object.remove("expect").unwrap_or(Value::Null);
        let suggest = object.remove("suggest").unwrap_or(Value::Null);
        Ok(Self {
            expect: serde_json::from_value(expect).map_err(D::Error::custom)?,
            suggest: serde_json::from_value(suggest).map_err(D::Error::custom)?,
            operation: serde_json::from_value(value).map_err(D::Error::custom)?,
        })
    }
}

/// Text steps and new paragraphs carry exactly one of `text` and an array of `runs`.
fn text_xor_runs(object: &serde_json::Map<String, Value>, what: &str) -> Result<(), String> {
    match (object.get("text"), object.get("runs")) {
        (Some(_), None) | (None, Some(Value::Array(_))) => Ok(()),
        _ => Err(format!(
            "{what} takes exactly one of \"text\" or an array of \"runs\""
        )),
    }
}

impl<'de> Deserialize<'de> for ParagraphInput {
    fn deserialize<D: Deserializer<'de>>(deserializer: D) -> Result<Self, D::Error> {
        let value = Value::deserialize(deserializer)?;
        if let Some(object) = value.as_object() {
            text_xor_runs(object, "a paragraph").map_err(D::Error::custom)?;
        }
        wire::ParagraphInputDef::deserialize(value).map_err(D::Error::custom)
    }
}

impl<'de> Deserialize<'de> for EditOperation {
    fn deserialize<D: Deserializer<'de>>(deserializer: D) -> Result<Self, D::Error> {
        let value = Value::deserialize(deserializer)?;
        if let Some(object) = value.as_object()
            && matches!(
                object.get("op").and_then(Value::as_str),
                Some("insertText" | "replaceText")
            )
        {
            text_xor_runs(object, "a text step").map_err(D::Error::custom)?;
        }
        wire::EditOperationDef::deserialize(value).map_err(D::Error::custom)
    }
}

/// The derived wire formats, private so that only the checked [`Deserialize`] impls reach them.
mod wire {
    use serde::Deserialize;
    use serde_json::Value;

    use super::{
        ContentControlSelector, EditOperation, OnUnsupported, ParagraphInput, ParagraphTarget,
        TargetEdge, TextRun, TextTarget,
    };

    #[derive(Deserialize)]
    #[serde(
        remote = "ParagraphInput",
        rename_all = "camelCase",
        deny_unknown_fields
    )]
    pub(super) struct ParagraphInputDef {
        #[serde(default)]
        text: String,
        #[serde(default)]
        runs: Option<Vec<TextRun>>,
        #[serde(default)]
        style_id: Option<String>,
    }

    #[derive(Deserialize)]
    #[serde(
        remote = "EditOperation",
        tag = "op",
        rename_all = "camelCase",
        rename_all_fields = "camelCase",
        deny_unknown_fields
    )]
    pub(super) enum EditOperationDef {
        InsertText {
            target: TextTarget,
            at: TargetEdge,
            #[serde(default)]
            text: String,
            #[serde(default)]
            runs: Option<Vec<TextRun>>,
        },
        ReplaceText {
            target: TextTarget,
            #[serde(default)]
            text: String,
            #[serde(default)]
            runs: Option<Vec<TextRun>>,
        },
        DeleteText {
            target: TextTarget,
        },
        InsertParagraphs {
            target: ParagraphTarget,
            at: TargetEdge,
            paragraphs: Vec<ParagraphInput>,
        },
        DeleteParagraphs {
            story: String,
            first_para_id: String,
            last_para_id: String,
        },
        SetParagraphStyle {
            target: ParagraphTarget,
            style_id: String,
        },
        InsertPageBreakAfter {
            target: ParagraphTarget,
        },
        InsertSectionBreakAfter {
            target: ParagraphTarget,
            kind: String,
        },
        SetSectionProperties {
            section: String,
            properties: Value,
        },
        SetContentControlText {
            target: ContentControlSelector,
            text: String,
        },
        SetCheckbox {
            target: ContentControlSelector,
            checked: bool,
        },
        FormatText {
            target: TextTarget,
            #[serde(default)]
            set: Option<serde_json::Map<String, Value>>,
            #[serde(default)]
            clear: Option<Value>,
            #[serde(default)]
            on_unsupported: OnUnsupported,
        },
    }
}

#[derive(Clone, Debug, Deserialize, Eq, PartialEq)]
#[serde(rename_all = "camelCase", deny_unknown_fields)]
pub struct EditRequest {
    pub expect_version: DocumentVersion,
    #[serde(default)]
    pub source: EditSource,
    #[serde(default)]
    pub history: EditHistory,
    pub steps: Vec<EditStep>,
}

impl EditRequest {
    /// Parses a request. A `setContentControlText` text holding an unpaired UTF-16 surrogate,
    /// which JSON written from JavaScript can escape but no Rust string can hold, fails its step
    /// as `invalid-text` instead of failing the parse.
    pub fn from_json(json: &str) -> Result<Result<Self, EditFailure>, serde_json::Error> {
        let error = match serde_json::from_str(json) {
            Ok(request) => return Ok(Ok(request)),
            Err(error) => error,
        };
        let Some(Ok(request)) =
            mark_lone_surrogates(json).map(|marked| serde_json::from_str::<Self>(&marked))
        else {
            return Err(error);
        };
        request
            .steps
            .iter()
            .enumerate()
            .find_map(|(index, step)| match &step.operation {
                EditOperation::SetContentControlText { target, text }
                    if text.contains(LONE_SURROGATE) =>
                {
                    Some(
                        failure(
                            EditFailureCode::InvalidStep,
                            "the text holds an unpaired UTF-16 surrogate".to_owned(),
                            Some(EditTarget::ContentControl {
                                selector: target.clone(),
                            }),
                        )
                        .because(EditFailureReason::InvalidText)
                        .at(index as u32),
                    )
                }
                _ => None,
            })
            .map(Err)
            .ok_or(error)
    }
}

/// What [`mark_lone_surrogates`] writes for an unpaired surrogate; content controls refuse it.
const LONE_SURROGATE: char = '\u{FFFF}';

/// `json` with each escaped unpaired UTF-16 surrogate replaced by [`LONE_SURROGATE`], or `None`
/// when it holds none.
fn mark_lone_surrogates(json: &str) -> Option<String> {
    let bytes = json.as_bytes();
    let unit = |at: usize| {
        (bytes.get(at) == Some(&b'\\') && bytes.get(at + 1) == Some(&b'u'))
            .then(|| json.get(at + 2..at + 6))
            .flatten()
            .and_then(|hex| u16::from_str_radix(hex, 16).ok())
    };
    let mut marked = String::with_capacity(json.len());
    let (mut copied, mut at) = (0, 0);
    while at < bytes.len() {
        if bytes[at] != b'\\' {
            at += 1;
            continue;
        }
        match unit(at) {
            Some(0xD800..=0xDBFF) if matches!(unit(at + 6), Some(0xDC00..=0xDFFF)) => at += 12,
            Some(0xD800..=0xDFFF) => {
                marked.push_str(&json[copied..at]);
                marked.push_str("\\uffff");
                at += 6;
                copied = at;
            }
            Some(_) => at += 6,
            None => at += 2,
        }
    }
    (copied > 0).then(|| {
        marked.push_str(&json[copied..]);
        marked
    })
}

/// A tracked replacement with explicit runs over `start..end` of the accepted text of the
/// `paragraph`-th paragraph of `story`, for comparisons. Empty `runs` delete; an empty range
/// inserts.
#[derive(Clone, Debug, PartialEq)]
pub(crate) struct RichReplacement {
    pub story: String,
    pub paragraph: usize,
    pub start: u32,
    pub end: u32,
    pub expect: EditGuard,
    pub runs: Vec<RichRun>,
    pub suggest: EditSuggestion,
}

/// One step of a batch: a request step, or a comparison's rich replacement.
#[derive(Clone, Copy)]
pub(crate) enum BatchStep<'a> {
    Edit(&'a EditStep),
    Rich(&'a RichReplacement),
}

impl<'a> BatchStep<'a> {
    /// The story the step names, when it names one before resolving.
    fn story(self) -> Option<&'a str> {
        let step = match self {
            Self::Edit(step) => step,
            Self::Rich(rich) => return Some(rich.story.as_str()),
        };
        match &step.operation {
            EditOperation::InsertText { target, .. }
            | EditOperation::ReplaceText { target, .. }
            | EditOperation::DeleteText { target }
            | EditOperation::FormatText { target, .. } => Some(target.story()),
            EditOperation::InsertParagraphs { target, .. }
            | EditOperation::SetParagraphStyle { target, .. }
            | EditOperation::InsertPageBreakAfter { target }
            | EditOperation::InsertSectionBreakAfter { target, .. } => Some(target.story.as_str()),
            EditOperation::DeleteParagraphs { story, .. } => Some(story.as_str()),
            EditOperation::SetSectionProperties { .. }
            | EditOperation::SetContentControlText { .. }
            | EditOperation::SetCheckbox { .. } => None,
        }
    }
}

#[derive(Clone, Copy, Debug, Deserialize, Eq, PartialEq, Serialize)]
#[serde(rename_all = "kebab-case")]
#[non_exhaustive]
pub enum EditFailureCode {
    StaleVersion,
    MissingTarget,
    AmbiguousTarget,
    ContentMismatch,
    OverlappingSteps,
    LockedTarget,
    TrackedRevisionConflict,
    Unsupported,
    InvalidStep,
    LimitExceeded,
}

/// Why a step was refused, beside its failure code: content-control reasons, and a target in a
/// table cell that a live table names while its story is missing or removed.
#[derive(Clone, Copy, Debug, Deserialize, Eq, PartialEq, Serialize)]
#[serde(rename_all = "kebab-case")]
pub enum EditFailureReason {
    MissingControl,
    MissingTag,
    AmbiguousTag,
    AmbiguousControlId,
    MissingOoxmlId,
    AmbiguousOoxmlId,
    ContentLocked,
    BoundControl,
    UnsupportedControlType,
    UnsupportedChildren,
    NestedControls,
    UnknownLock,
    UnsupportedSuggestion,
    ProvenanceUnavailable,
    UnsupportedStory,
    MultilineNotAllowed,
    InvalidText,
    CellHasNoStory,
}

/// What a failure or preview refers to: a step's text target or a paragraph span.
#[derive(Clone, Debug, Deserialize, Eq, PartialEq, Serialize)]
#[serde(
    tag = "kind",
    rename_all = "camelCase",
    rename_all_fields = "camelCase"
)]
#[non_exhaustive]
pub enum EditTarget {
    Paragraph(ParagraphTarget),
    Range(TextRange),
    Search {
        text: String,
        within: SearchScope,
        view: EditTextView,
    },
    Paragraphs {
        story: String,
        first_para_id: String,
        last_para_id: String,
    },
    ContentControl {
        selector: ContentControlSelector,
    },
}

/// The content control a step resolved to, and where it is.
#[derive(Clone, Debug, Deserialize, Eq, PartialEq, Serialize)]
#[serde(rename_all = "camelCase")]
pub struct ResolvedControl {
    pub control_id: String,
    pub anchor: Anchor,
}

#[derive(Clone, Debug, Deserialize, Eq, PartialEq, Serialize)]
#[serde(rename_all = "camelCase")]
pub struct EditFailure {
    pub code: EditFailureCode,
    #[serde(default, skip_serializing_if = "Option::is_none")]
    pub reason: Option<EditFailureReason>,
    #[serde(default, skip_serializing_if = "Option::is_none")]
    pub step_index: Option<u32>,
    #[serde(default, skip_serializing_if = "Option::is_none")]
    pub conflicting_step_index: Option<u32>,
    #[serde(default, skip_serializing_if = "Option::is_none")]
    pub target: Option<Box<EditTarget>>,
    pub message: String,
}

impl EditFailure {
    fn at(mut self, step_index: u32) -> Self {
        self.step_index = Some(step_index);
        self
    }

    fn because(mut self, reason: EditFailureReason) -> Self {
        self.reason = Some(reason);
        self
    }
}

/// A policy refusal; the document is untouched at `version`.
#[derive(Clone, Debug, Deserialize, Eq, PartialEq, Serialize)]
#[serde(rename_all = "camelCase")]
pub struct EditRefusal {
    pub version: DocumentVersion,
    pub failure: EditFailure,
}

pub(crate) fn failure(
    code: EditFailureCode,
    message: String,
    target: Option<EditTarget>,
) -> EditFailure {
    EditFailure {
        code,
        reason: None,
        step_index: None,
        conflicting_step_index: None,
        target: target.map(Box::new),
        message,
    }
}

/// The refusal of a step aimed at a table cell that a live table names while its story is missing
/// or removed.
pub(crate) fn cell_has_no_story(story: &str, target: Option<EditTarget>) -> EditFailure {
    let message = EditError::CellHasNoStory(story.to_owned()).to_string();
    let refused = failure(EditFailureCode::Unsupported, message, target);
    refused.because(EditFailureReason::CellHasNoStory)
}

pub(crate) fn refusal(version: DocumentVersion, failure: EditFailure) -> EditRefusal {
    EditRefusal { version, failure }
}

fn holds_pending<T: ReadTxn>(txn: &T) -> bool {
    txn.store().pending_update().is_some() || txn.store().pending_ds().is_some()
}

fn unintegrated(version: DocumentVersion) -> EditRefusal {
    refusal(
        version,
        failure(
            EditFailureCode::Unsupported,
            "the document holds updates that are not integrated yet".to_owned(),
            None,
        ),
    )
}

/// What one step did, in request order. Ranges use the final accepted view; a deletion reports
/// its collapsed boundary, and removed paragraph ids are history, not anchors.
#[derive(Clone, Debug, Deserialize, Eq, PartialEq, Serialize)]
#[serde(rename_all = "camelCase")]
pub struct EditReceipt {
    pub step_index: u32,
    pub changed: bool,
    #[serde(default, skip_serializing_if = "Option::is_none")]
    pub range: Option<TextRange>,
    pub new_paragraphs: Vec<ParagraphTarget>,
    pub removed_paragraphs: Vec<ParagraphTarget>,
    pub revision_ids: Vec<String>,
    #[serde(default, skip_serializing_if = "Option::is_none")]
    pub control: Option<ResolvedControl>,
    /// Paragraphs a `formatText` step with `onUnsupported: skip` left as they are.
    #[serde(default, skip_serializing_if = "Vec::is_empty")]
    pub skipped: Vec<SkippedParagraph>,
}

/// What one step would do, resolved against the validated state. It reserves nothing.
#[derive(Clone, Debug, Deserialize, Eq, PartialEq, Serialize)]
#[serde(rename_all = "camelCase")]
pub struct EditPreview {
    pub step_index: u32,
    pub target: EditTarget,
    pub would_change: bool,
    pub new_paragraph_count: u32,
    pub would_create_revisions: bool,
    #[serde(default, skip_serializing_if = "Option::is_none")]
    pub control: Option<ResolvedControl>,
}

#[derive(Clone, Debug, Deserialize, Eq, PartialEq, Serialize)]
#[serde(rename_all = "camelCase")]
pub struct EditValidation {
    pub base_version: DocumentVersion,
    pub would_apply: bool,
    pub previews: Vec<EditPreview>,
}

#[derive(Clone, Debug, Deserialize, Eq, PartialEq, Serialize)]
#[serde(rename_all = "camelCase")]
pub struct EditApplication {
    pub base_version: DocumentVersion,
    pub version: DocumentVersion,
    /// False when every step was a no-op: no history, notification or version change.
    pub applied: bool,
    pub source: EditSource,
    pub changed_stories: Vec<String>,
    pub receipts: Vec<EditReceipt>,
}

/// A replacement of many places as one step, as a person replaces all matches.
#[derive(Debug, Deserialize)]
#[serde(rename_all = "camelCase", deny_unknown_fields)]
pub(crate) struct PlacesRequest {
    pub(crate) expect_version: DocumentVersion,
    pub(crate) targets: Vec<TextRange>,
    pub(crate) text: String,
    #[serde(default)]
    pub(crate) suggest: Option<EditSuggestion>,
}

#[derive(Debug, Serialize)]
#[serde(rename_all = "camelCase")]
pub(crate) struct PlacesReplaced {
    pub(crate) version: DocumentVersion,
    pub(crate) applied: bool,
    pub(crate) replaced: usize,
    /// Places that cannot be changed and stayed.
    pub(crate) kept: usize,
    pub(crate) changed_stories: Vec<String>,
}

/// JSON of a policy outcome: the success body or the refusal, tagged with `ok`.
pub(crate) fn outcome_json<T: Serialize, R: Serialize>(
    outcome: &Result<T, R>,
) -> Result<String, serde_json::Error> {
    let mut value = match outcome {
        Ok(body) => serde_json::to_value(body)?,
        Err(refusal) => serde_json::to_value(refusal)?,
    };
    if let Value::Object(object) = &mut value {
        object.insert("ok".to_owned(), Value::Bool(outcome.is_ok()));
    }
    serde_json::to_string(&value)
}

enum Effect {
    Insert {
        at: u32,
        runs: Vec<OverlayRun>,
        ctx: EditCtx,
    },
    Replace {
        start: u32,
        end: u32,
        runs: Vec<OverlayRun>,
        ctx: EditCtx,
    },
    Delete {
        start: u32,
        end: u32,
        ctx: EditCtx,
    },
    Rich {
        start: u32,
        end: u32,
        runs: Vec<RichRun>,
        ctx: EditCtx,
    },
    Paragraphs {
        at: u32,
        records: Vec<ParagraphRecord>,
    },
    PageBreak {
        at: u32,
        split: bool,
    },
    RemoveParagraphs {
        start: u32,
        end: u32,
    },
    Style(StylePlan),
    Control(ControlFill),
    Section(crate::sections::SectionPlan),
    Format {
        start: u32,
        end: u32,
        set: Vec<(String, yrs::Any)>,
        clear: Option<crate::format::ClearMarks>,
        paragraph_style: Option<String>,
        source: Option<std::sync::Arc<SourceMetadata>>,
        para_id: String,
        skip: bool,
        ctx: EditCtx,
    },
}

impl Effect {
    /// The story index the effect starts at, for effects that shift later indices.
    fn shifting_start(&self) -> Option<u32> {
        match self {
            Self::Insert { at, .. } | Self::Paragraphs { at, .. } | Self::PageBreak { at, .. } => {
                Some(*at)
            }
            Self::Replace { start, .. }
            | Self::Delete { start, .. }
            | Self::Rich { start, .. }
            | Self::RemoveParagraphs { start, .. } => Some(*start),
            Self::Style(_) | Self::Control(_) | Self::Section(_) | Self::Format { .. } => None,
        }
    }
}

/// A raw story interval or boundary a step mutates, in the captured state.
#[derive(Clone, Copy)]
enum Claim {
    Span(u32, u32),
    Point(u32),
}

impl Claim {
    fn conflicts(self, other: Self) -> bool {
        match (self, other) {
            (Self::Span(a, b), Self::Span(c, d)) => a < d && c < b,
            (Self::Point(p), Self::Point(q)) => p == q,
            (Self::Point(p), Self::Span(a, b)) | (Self::Span(a, b), Self::Point(p)) => {
                a <= p && p <= b
            }
        }
    }
}

/// Where a step's receipt range comes from.
enum Shape {
    /// `len` final units starting at captured index `start`.
    Raw {
        start: u32,
        len: u32,
    },
    /// `len` final units a replacement at captured index `start` inserted,
    /// after whatever struck-out text it kept ahead of them.
    Replacement {
        start: u32,
        len: u32,
    },
    Paragraph(String),
    NewParagraphs,
    /// Every paragraph of the step's story.
    Story,
}

struct Planned {
    index: u32,
    story: String,
    target: EditTarget,
    claims: Vec<Claim>,
    touched: Vec<String>,
    exclusive: bool,
    effect: Option<Effect>,
    shape: Shape,
    removed: Vec<String>,
    /// Paragraphs guaranteed before staging.
    new_paragraph_count: u32,
    suggest: bool,
    control: Option<ResolvedControl>,
    /// Another story the step changes: a block control's owning story.
    also_changes: Option<String>,
    /// Fills the copy of the step's control that another story reading its part holds; it
    /// has no preview or receipt of its own.
    companion: bool,
}

impl Planned {
    fn conflicts(&self, other: &Self) -> bool {
        if self.story != other.story {
            return false;
        }
        let shared = |owner: &Self, other: &Self| {
            owner.exclusive && owner.touched.iter().any(|id| other.touched.contains(id))
        };
        shared(self, other)
            || shared(other, self)
            || self
                .claims
                .iter()
                .any(|mine| other.claims.iter().any(|theirs| mine.conflicts(*theirs)))
    }
}

struct Plan {
    base_version: DocumentVersion,
    nonce: u64,
    epoch: u64,
    source: EditSource,
    steps: Vec<Planned>,
    direct: bool,
    first_numbered_refusal: Option<EditFailure>,
}

#[derive(Clone, Copy)]
enum Capture {
    None,
    Replica,
    Direct,
}

fn direct_admissible<T: ReadTxn>(doc: &EditingDoc, txn: &T, steps: &[Planned]) -> bool {
    if txn.root_refs().any(|(name, _)| {
        ![
            crate::STORIES,
            crate::REMOVED_STORIES,
            crate::COMMENTS,
            crate::RAW_INLINES,
            crate::part_metadata::PART_METADATA,
            crate::shape_styles::SHAPE_STYLES,
            crate::document_properties::DOCUMENT_PROPERTIES,
            crate::style_languages::STYLE_LANGUAGES,
            crate::list_definitions::LIST_DEFINITIONS,
            crate::section_margins::SECTION_MARGINS,
            crate::identity::PARAGRAPH_IDS,
            crate::identity::SOURCE_PARAGRAPH_IDS,
            crate::identity::SESSION,
        ]
        .contains(&name)
    }) || steps.iter().any(|planned| planned.companion)
        || !steps.iter().any(|planned| planned.effect.is_some())
    {
        return false;
    }
    let mut snapshots = HashMap::new();
    let mut removals = HashMap::new();
    for planned in steps {
        let effect = match &planned.effect {
            Some(Effect::Insert { at, .. }) => Some((*at, *at, true)),
            Some(Effect::Replace {
                start, end, runs, ..
            }) => Some((*start, *end, runs.iter().any(|run| !run.text.is_empty()))),
            Some(Effect::Delete { start, end, .. }) => Some((*start, *end, false)),
            None => None,
            _ => return false,
        };
        let Ok(story) = story_ref(txn, &planned.story) else {
            return false;
        };
        let chunks = snapshots
            .entry(planned.story.as_str())
            .or_insert_with(|| doc.chunk_snapshot(&planned.story, &story, txn));
        if chunks.last().is_none_or(|chunk| {
            !matches!(chunk.kind, crate::ops::ChunkKind::Pilcrow(_))
                || chunk.end() != story.len(txn)
        }) {
            return false;
        }
        if let Some(
            Effect::Replace {
                start, end, ctx, ..
            }
            | Effect::Delete { start, end, ctx },
        ) = &planned.effect
            && start < end
            && (!ctx.is_suggesting()
                || chunks.iter().any(|chunk| {
                    chunk.start < *end && *start < chunk.end() && chunk.attr_active(crate::INS)
                }))
        {
            let count = removals.entry(planned.story.as_str()).or_insert(0_u32);
            *count += 1;
            if *count > 1 {
                return false;
            }
        }
        let mut first = 0;
        let mut contained = effect.is_none();
        for mark in chunks.iter() {
            let crate::ops::ChunkKind::Pilcrow(_) = &mark.kind else {
                continue;
            };
            let contains = effect
                .is_some_and(|(start, end, _)| first <= start && start <= end && end <= mark.start);
            contained |= contains;
            first = mark.end();
        }
        if !contained {
            return false;
        }
        if let Some((start, end, true)) = effect
            && [start, end].into_iter().any(|index| {
                crate::identity::would_promote_at(doc, txn, &planned.story, &story, index)
            })
        {
            return false;
        }
    }
    true
}

/// The captured base state a batch stages against.
struct Base {
    update: Vec<u8>,
    state_vector: StateVector,
}

impl Base {
    fn capture<T: ReadTxn>(txn: &T, limit: usize) -> Result<Self, EditFailure> {
        let update = deterministic::encode_state_as_update_v1(txn, &StateVector::default());
        if update.len() > limit {
            return Err(failure(
                EditFailureCode::LimitExceeded,
                format!("batches stage documents of at most {limit} bytes"),
                None,
            ));
        }
        Ok(Self {
            update,
            state_vector: txn.state_vector(),
        })
    }
}

/// A plan executed on a private clone, with the update that adopts it.
struct Staged {
    stage: EditingDoc,
    executed: Vec<Option<Executed>>,
    changed_stories: Vec<String>,
    update: Vec<u8>,
    tracks_text_provenance: bool,
}

fn unsupported(message: impl Into<String>, target: &EditTarget) -> EditFailure {
    failure(
        EditFailureCode::Unsupported,
        message.into(),
        Some(target.clone()),
    )
}

fn revision_conflict(message: impl Into<String>, target: &EditTarget) -> EditFailure {
    failure(
        EditFailureCode::TrackedRevisionConflict,
        message.into(),
        Some(target.clone()),
    )
}

fn invalid(message: impl Into<String>, target: &EditTarget) -> EditFailure {
    failure(
        EditFailureCode::InvalidStep,
        message.into(),
        Some(target.clone()),
    )
}

fn guard(expect: &Option<EditGuard>, actual: &str, target: &EditTarget) -> Result<(), EditFailure> {
    match expect {
        Some(expected) if expected.text != actual => Err(failure(
            EditFailureCode::ContentMismatch,
            format!(
                "the target reads {actual:?}, not the expected {:?}",
                expected.text
            ),
            Some(target.clone()),
        )),
        _ => Ok(()),
    }
}

fn edit_ctx(suggest: &Option<EditSuggestion>, target: &EditTarget) -> Result<EditCtx, EditFailure> {
    match suggest {
        None => Ok(EditCtx::local(String::new(), String::new())),
        Some(suggestion) if suggestion.author.is_empty() || suggestion.date.is_empty() => Err(
            invalid("a suggestion requires an author and a date", target),
        ),
        Some(suggestion) => {
            Ok(EditCtx::local(suggestion.author.clone(), suggestion.date.clone()).suggesting())
        }
    }
}

fn require_source<'a>(
    source: Option<&'a SourceMetadata>,
    target: &EditTarget,
) -> Result<&'a SourceMetadata, EditFailure> {
    source.ok_or_else(|| {
        unsupported(
            "paragraph structure and styles need a document opened from DOCX bytes in this session",
            target,
        )
    })
}

fn refuse_suggestion(step: &EditStep, target: &EditTarget) -> Result<(), EditFailure> {
    if step.suggest.is_some() {
        return Err(unsupported(
            "this operation cannot be recorded as a tracked change",
            target,
        ));
    }
    Ok(())
}

fn inserted_units(step: &BatchStep<'_>) -> (usize, usize) {
    let step = match step {
        BatchStep::Edit(step) => step,
        BatchStep::Rich(rich) => {
            return (
                rich.runs
                    .iter()
                    .map(|run| utf16_len(&run.text) as usize)
                    .sum(),
                0,
            );
        }
    };
    let length = |text: &str| {
        if matches!(step.operation, EditOperation::ReplaceText { .. }) {
            return text.encode_utf16().count();
        }
        text.chars()
            .filter(|&ch| xml_character(ch) || ch == '\u{b}')
            .map(char::len_utf16)
            .sum::<usize>()
    };
    let units = |text: &str, runs: &Option<Vec<TextRun>>| {
        length(text)
            + runs
                .iter()
                .flatten()
                .map(|run| length(&run.text))
                .sum::<usize>()
    };
    match &step.operation {
        EditOperation::InsertText { text, runs, .. }
        | EditOperation::ReplaceText { text, runs, .. } => (units(text, runs), 0),
        EditOperation::SetContentControlText { text, .. } => (utf16_len(text) as usize, 0),
        EditOperation::InsertParagraphs { paragraphs, .. } => (
            paragraphs
                .iter()
                .map(|paragraph| units(&paragraph.text, &paragraph.runs))
                .sum(),
            paragraphs.len(),
        ),
        _ => (0, 0),
    }
}

fn check_budget(steps: &[BatchStep<'_>]) -> Result<(), EditFailure> {
    let limit = |message: String| failure(EditFailureCode::LimitExceeded, message, None);
    if steps.len() > MAX_STEPS {
        return Err(limit(format!("a batch holds at most {MAX_STEPS} steps")));
    }
    let (units, paragraphs) = steps.iter().map(inserted_units).fold(
        (0, 0),
        |(units, paragraphs), (more_units, more_paragraphs)| {
            (units + more_units, paragraphs + more_paragraphs)
        },
    );
    if units > MAX_INSERTED_UNITS {
        return Err(limit(format!(
            "a batch inserts at most {MAX_INSERTED_UNITS} UTF-16 units"
        )));
    }
    if paragraphs > MAX_INSERTED_PARAGRAPHS {
        return Err(paragraph_limit());
    }
    Ok(())
}

fn paragraph_limit() -> EditFailure {
    failure(
        EditFailureCode::LimitExceeded,
        format!("a batch inserts at most {MAX_INSERTED_PARAGRAPHS} paragraphs"),
        None,
    )
}

/// Whether `place` names a line whose mark a pending change moves.
fn lies_in_joined_line<T: ReadTxn>(views: &mut Views<'_, T>, place: &TextRange) -> bool {
    let line = ParagraphTarget {
        story: place.story.clone(),
        para_id: place.start.para_id.clone(),
    };
    place.start.para_id == place.end.para_id
        && place.start.offset <= place.end.offset
        && views
            .paragraph(&line, place.view)
            .is_ok_and(|(view, index)| view.structurally_revised(index))
}

/// What a text step or new paragraph holds.
#[derive(Clone, Copy)]
enum Content<'a> {
    Plain(&'a str),
    Runs(&'a [TextRun]),
}

impl<'a> Content<'a> {
    fn of(
        text: &'a str,
        runs: &'a Option<Vec<TextRun>>,
        target: &EditTarget,
    ) -> Result<Self, EditFailure> {
        match runs {
            Some(_) if !text.is_empty() => Err(invalid(
                "a step carries exactly one of text and runs",
                target,
            )),
            Some(runs) => Ok(Self::Runs(runs)),
            None => Ok(Self::Plain(text)),
        }
    }

    /// The runs to insert; `runs` must be non-empty and every run's text too.
    fn runs(self, target: &EditTarget, replaced: &str) -> Result<Vec<OverlayRun>, EditFailure> {
        let filter = replaced.chars().all(xml_character);
        let clean = |text: &'a str| {
            if filter {
                edit_text(text)
            } else {
                Cow::Borrowed(text)
            }
        };
        let runs = match self {
            Self::Plain(text) => return Ok(vec![OverlayRun::plain(&clean(text))]),
            Self::Runs(runs) => runs,
        };
        if runs.is_empty() {
            return Err(invalid("runs must hold at least one run", target));
        }
        let mut content = Vec::with_capacity(runs.len());
        for run in runs {
            if run.text.is_empty() {
                return Err(invalid("a run's text must not be empty", target));
            }
            let overlay = match &run.marks {
                Some(marks) => crate::format::text_marks_overlay(marks)
                    .map_err(|message| invalid(message, target))?,
                None => Vec::new(),
            };
            let text = clean(&run.text);
            if !text.is_empty() {
                content.push(OverlayRun {
                    text: text.into_owned(),
                    overlay,
                });
            }
        }
        Ok(content)
    }
}

/// What a text step writes over its selection.
#[derive(Clone, Copy)]
enum Replacement<'a> {
    Insert(Content<'a>, TargetEdge),
    Text(Content<'a>),
    Rich(&'a [RichRun]),
    Delete,
}

/// Text steps: insertion at an unambiguous boundary, or a contiguous run of plain text.
fn plan_text<T: ReadTxn>(
    views: &mut Views<'_, T>,
    source: Option<&SourceMetadata>,
    index: u32,
    step: &EditStep,
    target: &TextTarget,
    replacement: Replacement<'_>,
) -> Result<Planned, EditFailure> {
    let requested = EditTarget::from(target.clone());
    let selection = views.text(target)?;
    plan_selection(
        views,
        source,
        index,
        (&step.expect, &step.suggest),
        requested,
        selection,
        replacement,
    )
}

/// A comparison's rich replacement, resolved by paragraph position in the captured state.
fn plan_rich<T: ReadTxn>(
    views: &mut Views<'_, T>,
    source: Option<&SourceMetadata>,
    index: u32,
    rich: &RichReplacement,
) -> Result<Planned, EditFailure> {
    let missing = || {
        failure(
            EditFailureCode::MissingTarget,
            format!(
                "paragraph {} of story {:?} was not found",
                rich.paragraph, rich.story
            ),
            None,
        )
    };
    let story = views
        .story(&rich.story, EditTextView::Accepted)
        .ok_or_else(missing)?;
    let paragraph = story.paragraphs.get(rich.paragraph).ok_or_else(missing)?;
    let position = |offset: u32| crate::TextPosition {
        para_id: paragraph.para_id.clone(),
        offset,
    };
    let requested = EditTarget::Range(TextRange {
        story: rich.story.clone(),
        start: position(rich.start),
        end: position(rich.end),
        view: EditTextView::Accepted,
    });
    if rich.end < rich.start
        || rich.end > paragraph.len()
        || !paragraph.is_scalar_boundary(rich.start)
        || !paragraph.is_scalar_boundary(rich.end)
    {
        return Err(invalid(
            "the replaced range is not a scalar range of the paragraph",
            &requested,
        ));
    }
    let selection = Selection {
        view: story,
        paragraph: rich.paragraph,
        start: rich.start,
        end: rich.end,
    };
    plan_selection(
        views,
        source,
        index,
        (&Some(rich.expect.clone()), &Some(rich.suggest.clone())),
        requested,
        selection,
        Replacement::Rich(&rich.runs),
    )
}

/// The pending changes a selection meets; each of them is a reason not to write there.
struct PendingChanges {
    /// A change of a paragraph mark moves where the line begins or ends.
    mark: bool,
    /// Runs kept from the source carry changes of their formatting.
    runs: bool,
    /// Text inside the selection is not shown.
    hidden: bool,
    /// Text inside the selection is inserted.
    inserted: bool,
    /// Text inside the selection is deleted, as the original view shows it.
    struck: bool,
    /// Text inside the selection has suggested formatting.
    formatted: bool,
    /// The selection touches a change, into which a suggestion would merge.
    beside: bool,
}

impl PendingChanges {
    fn at(selection: &Selection) -> Self {
        let paragraph = selection.paragraph();
        let (start, end) = (selection.start, selection.end);
        let (raw_start, raw_end) = (paragraph.raw_at(start), paragraph.raw_after(end));
        let stamps = paragraph.has_stamped_in(start, end);
        let stamped = |raw: u32| {
            raw >= paragraph.node_start && raw < paragraph.pilcrow && paragraph.stamped_at(raw)
        };
        Self {
            mark: selection.view.structurally_revised(selection.paragraph),
            runs: paragraph.run_revisions,
            hidden: raw_end.checked_sub(raw_start) != Some(end - start),
            inserted: stamps && selection.view.view == EditTextView::Accepted,
            struck: stamps && selection.view.view == EditTextView::Original,
            formatted: paragraph.has_suggested_formatting_in(start, end),
            beside: raw_start.checked_sub(1).is_some_and(stamped) || stamped(raw_end),
        }
    }

    /// Whether anything but inserted text is in the way, which is replaced as Word replaces it.
    fn keep_from_replacing(&self, suggesting: bool) -> bool {
        let Self {
            mark,
            runs,
            hidden,
            inserted: _,
            struck,
            formatted,
            beside,
        } = self;
        *mark || *runs || *hidden || *struck || *formatted || (suggesting && *beside)
    }
}

fn plan_selection<T: ReadTxn>(
    views: &mut Views<'_, T>,
    source: Option<&SourceMetadata>,
    index: u32,
    (expect, suggest): (&Option<EditGuard>, &Option<EditSuggestion>),
    requested: EditTarget,
    selection: Selection,
    replacement: Replacement<'_>,
) -> Result<Planned, EditFailure> {
    let selected = selection.text();
    guard(expect, &selected, &requested)?;
    let story = selection.view.story.clone();
    views.check_story_writable(&story, &requested)?;
    check_opaque_order(views, source, &story, &requested)?;
    let pending = PendingChanges::at(&selection);
    if pending.mark {
        return Err(revision_conflict(
            "the paragraph has a pending paragraph-mark revision",
            &requested,
        ));
    }
    if pending.runs {
        return Err(revision_conflict(
            "the paragraph's runs carry tracked formatting changes",
            &requested,
        ));
    }
    let ctx = edit_ctx(suggest, &requested)?;
    let suggesting = suggest.is_some();
    let content = match replacement {
        Replacement::Insert(content, _) => content.runs(&requested, "")?,
        Replacement::Text(content) => content.runs(&requested, &selected)?,
        Replacement::Rich(_) | Replacement::Delete => Vec::new(),
    };
    let inserted: Vec<&str> = match replacement {
        Replacement::Insert(..) | Replacement::Text(_) => {
            content.iter().map(|run| run.text.as_str()).collect()
        }
        Replacement::Rich(runs) => runs.iter().map(|run| run.text.as_str()).collect(),
        Replacement::Delete => Vec::new(),
    };
    for text in &inserted {
        validate_text(text).map_err(|_| {
            invalid(
                "inserted text may not contain paragraph or line breaks; use insertParagraphs",
                &requested,
            )
        })?;
    }
    if matches!(replacement, Replacement::Rich(_))
        && inserted.iter().any(|text| text.contains('\u{FFFC}'))
    {
        return Err(invalid(
            "inserted runs may not contain object replacement characters",
            &requested,
        ));
    }
    let resolved = EditTarget::Range(selection.range());
    let paragraph = selection.paragraph();
    let previous_mark_change = selection.paragraph > 0
        && paragraph.node_start == paragraph.start
        && selection.view.paragraphs[selection.paragraph - 1]
            .mark
            .property_change();
    let inline_unit = |raw: u32| raw >= paragraph.node_start && raw < paragraph.pilcrow;
    let point = |offset: u32| -> Result<u32, EditFailure> {
        let (left, right) = (paragraph.raw_after(offset), paragraph.raw_at(offset));
        if left != right {
            return Err(revision_conflict(
                "the boundary is ambiguous next to hidden tracked content",
                &requested,
            ));
        }
        let source = if offset > 0 {
            Some(left - 1)
        } else {
            (offset < paragraph.len()).then_some(right)
        };
        if source.is_some_and(|raw| paragraph.stamped_at(raw)) {
            return Err(revision_conflict(
                "the insertion would inherit formatting from a tracked change",
                &requested,
            ));
        }
        if suggesting
            && ((left > 0 && inline_unit(left - 1) && paragraph.stamped_at(left - 1))
                || (inline_unit(right) && paragraph.stamped_at(right))
                || paragraph.mark.property_change()
                || (offset == 0 && previous_mark_change))
        {
            return Err(revision_conflict(
                "a suggestion here would merge into an existing tracked change",
                &requested,
            ));
        }
        Ok(left)
    };
    let span = |start: u32, end: u32| -> Result<(u32, u32), EditFailure> {
        let (raw_start, raw_end) = (paragraph.raw_at(start), paragraph.raw_after(end));
        if pending.hidden {
            return Err(revision_conflict(
                "the range bridges hidden tracked content",
                &requested,
            ));
        }
        if pending.inserted || pending.struck || (!suggesting && pending.formatted) {
            return Err(revision_conflict(
                "the range overlaps a tracked change",
                &requested,
            ));
        }
        if paragraph.has_atom_in(start, end) {
            if let Some(atom) = paragraph
                .atoms
                .iter()
                .find(|atom| (start..end).contains(&atom.offset))
            {
                let kind = match atom.kind {
                    AtomKind::LineBreak => "a line break",
                    AtomKind::Image => "an image",
                    AtomKind::ContentControl => "a content control",
                    AtomKind::NoteReference => "a note reference",
                    AtomKind::Field => "a field",
                    AtomKind::Other => "an inline object",
                };
                return Err(unsupported(
                    format!(
                        "the range includes {kind} at offset {}; replacing or deleting inline atoms is not supported, end the range before it or start after it",
                        atom.offset
                    ),
                    &requested,
                ));
            }
            return Err(unsupported(
                "replacing or deleting inline atoms is not supported",
                &requested,
            ));
        }
        if suggesting && pending.beside {
            return Err(revision_conflict(
                "a suggestion here would merge into an existing tracked change",
                &requested,
            ));
        }
        Ok((raw_start, raw_end))
    };
    let (start, end) = (selection.start, selection.end);
    let (claims, effect, shape) = match replacement {
        Replacement::Insert(_, edge) => {
            let at = point(if edge == TargetEdge::Start {
                start
            } else {
                end
            })?;
            let total = content.iter().map(|run| utf16_len(&run.text)).sum::<u32>();
            let effect = (total > 0).then(|| Effect::Insert {
                at,
                runs: content,
                ctx,
            });
            let len = if effect.is_some() { total } else { 0 };
            (
                vec![Claim::Point(at)],
                effect,
                Shape::Raw { start: at, len },
            )
        }
        Replacement::Text(_) => {
            let (raw_start, raw_end) = if start == end {
                let at = point(start)?;
                (at, at)
            } else {
                span(start, end)?
            };
            let claim = if raw_start == raw_end {
                Claim::Point(raw_start)
            } else {
                Claim::Span(raw_start, raw_end)
            };
            let total = content.iter().map(|run| utf16_len(&run.text)).sum::<u32>();
            let changed = content.iter().any(|run| !run.overlay.is_empty())
                || content
                    .iter()
                    .map(|run| run.text.as_str())
                    .collect::<String>()
                    != selected;
            let effect = changed.then(|| Effect::Replace {
                start: raw_start,
                end: raw_end,
                runs: content,
                ctx,
            });
            let len = if changed { total } else { raw_end - raw_start };
            (
                vec![claim],
                effect,
                Shape::Replacement {
                    start: raw_start,
                    len,
                },
            )
        }
        Replacement::Rich(runs) => {
            let (raw_start, raw_end) = if start == end {
                let at = point(start)?;
                (at, at)
            } else {
                span(start, end)?
            };
            let claim = if raw_start == raw_end {
                Claim::Point(raw_start)
            } else {
                Claim::Span(raw_start, raw_end)
            };
            let len = runs.iter().map(|run| utf16_len(&run.text)).sum::<u32>();
            let effect = (raw_start != raw_end || len > 0).then(|| Effect::Rich {
                start: raw_start,
                end: raw_end,
                runs: runs.to_vec(),
                ctx,
            });
            (
                vec![claim],
                effect,
                Shape::Replacement {
                    start: raw_start,
                    len,
                },
            )
        }
        Replacement::Delete => {
            if start == end {
                let at = paragraph.raw_at(start);
                (
                    vec![Claim::Point(at)],
                    None,
                    Shape::Raw { start: at, len: 0 },
                )
            } else {
                let (raw_start, raw_end) = span(start, end)?;
                (
                    vec![Claim::Span(raw_start, raw_end)],
                    Some(Effect::Delete {
                        start: raw_start,
                        end: raw_end,
                        ctx,
                    }),
                    Shape::Raw {
                        start: raw_start,
                        len: 0,
                    },
                )
            }
        }
    };
    Ok(Planned {
        index,
        story,
        target: resolved,
        claims,
        touched: vec![paragraph.para_id.clone()],
        exclusive: false,
        effect,
        shape,
        removed: Vec::new(),
        new_paragraph_count: 0,
        suggest: suggesting,
        control: None,
        also_changes: None,
        companion: false,
    })
}

#[derive(Default)]
struct NumberedInserts<'a> {
    enabled: bool,
    first_refusal: Option<EditFailure>,
    paragraphs: Vec<(u32, usize, &'a str, Cow<'a, str>)>,
    styles: HashMap<&'a str, docx_parse::StyleMap>,
}

fn unmarked_paragraph_text(paragraph: &ParagraphInput) -> Option<&str> {
    match paragraph.runs.as_deref() {
        None => Some(&paragraph.text),
        Some([run]) if run.marks.as_ref().is_none_or(serde_json::Map::is_empty) => Some(&run.text),
        _ => None,
    }
}

fn plan_insert_paragraphs<'a, T: ReadTxn>(
    views: &mut Views<'_, T>,
    source: Option<&SourceMetadata>,
    index: u32,
    step: &EditStep,
    (target, at): (&ParagraphTarget, TargetEdge),
    paragraphs: &'a [ParagraphInput],
    numbered: &mut NumberedInserts<'a>,
) -> Result<Planned, EditFailure> {
    let requested = EditTarget::Paragraph(target.clone());
    let (story, anchor_index) = views.paragraph(target, EditTextView::Accepted)?;
    let anchor = &story.paragraphs[anchor_index];
    guard(&step.expect, &anchor.text, &requested)?;
    views.check_story_writable(&target.story, &requested)?;
    refuse_suggestion(step, &requested)?;
    if story.structurally_revised(anchor_index) {
        return Err(revision_conflict(
            "the anchor paragraph has a pending paragraph-mark revision",
            &requested,
        ));
    }
    let source = require_source(source, &requested)?;
    check_opaque_order(views, Some(source), &target.story, &requested)?;
    let anchors = opaque_anchors(source, &story, &[], &requested)?;
    let (boundary, follower) = match at {
        TargetEdge::End => {
            let next = story
                .paragraphs
                .get(anchor_index + 1)
                .filter(|next| next.node_start == next.start);
            (anchor.pilcrow + 1, next.map(|next| next.para_id.as_str()))
        }
        TargetEdge::Start => (anchor.node_start, Some(anchor.para_id.as_str())),
    };
    if follower.is_some_and(|id| anchors.iter().any(|held| held == id)) {
        return Err(unsupported(
            "an opaque block sits at the insertion point",
            &requested,
        ));
    }
    let anchor_style = anchor.mark.style_id();
    let allow_numbered = at == TargetEdge::End
        && numbered.enabled
        && target.story == "body"
        && paragraphs.iter().all(|paragraph| {
            paragraph.style_id.is_some() && unmarked_paragraph_text(paragraph).is_some()
        });
    let mut records = Vec::with_capacity(paragraphs.len());
    for paragraph in paragraphs {
        let runs =
            Content::of(&paragraph.text, &paragraph.runs, &requested)?.runs(&requested, "")?;
        for run in &runs {
            validate_text(&run.text).map_err(|_| {
                invalid(
                    "paragraph text may not contain paragraph or line breaks",
                    &requested,
                )
            })?;
        }
        if let Some(style_id) = &paragraph.style_id
            && !source.has_paragraph_style(style_id)
        {
            return Err(invalid(
                format!("style {style_id:?} is not a paragraph style of this document"),
                &requested,
            ));
        }
        let style = paragraph.style_id.as_deref().or(anchor_style.as_deref());
        let mut styled = source
            .styled_paragraph(style)
            .map_err(|message| invalid(message, &requested))?;
        if settle_style_numbering(&mut styled.properties) {
            let first = numbered.first_refusal.get_or_insert_with(|| {
                let named = style.map_or_else(
                    || "the default paragraph style".to_owned(),
                    |id| format!("style {id:?}"),
                );
                unsupported(
                    format!(
                        "{named} defines list numbering, which v1 batches do not apply; {NUMBERING_FOLLOW_UP}"
                    ),
                    &requested,
                )
                .at(index)
            });
            let refused = || (*first).clone();
            let text = edit_text(unmarked_paragraph_text(paragraph).ok_or_else(&refused)?);
            let id = paragraph.style_id.as_deref().ok_or_else(&refused)?;
            if !allow_numbered
                || text.is_empty()
                || !text.bytes().all(|byte| (b' '..=b'~').contains(&byte))
            {
                return Err(refused());
            }
            if let std::collections::hash_map::Entry::Vacant(entry) = numbered.styles.entry(id) {
                let index = views.doc().source_index().ok_or_else(&refused)?;
                entry.insert(
                    source
                        .numbered_insert_styles(id, &index)
                        .ok_or_else(refused)?,
                );
            }
            numbered.paragraphs.push((index, records.len(), id, text));
            records.push(ParagraphRecord {
                text: String::new(),
                runs: Vec::new(),
                properties: Vec::new(),
                run: Vec::new(),
            });
            continue;
        }
        let (text, runs) = if paragraph.runs.is_some() {
            (String::new(), runs)
        } else {
            (runs.into_iter().next().unwrap().text, Vec::new())
        };
        records.push(ParagraphRecord {
            text,
            runs,
            properties: styled.properties,
            run: styled.run,
        });
    }
    let count = records.len() as u32;
    Ok(Planned {
        index,
        story: target.story.clone(),
        target: requested,
        claims: vec![Claim::Point(boundary)],
        touched: Vec::new(),
        exclusive: false,
        effect: (!records.is_empty()).then_some(Effect::Paragraphs {
            at: boundary,
            records,
        }),
        shape: Shape::NewParagraphs,
        removed: Vec::new(),
        new_paragraph_count: count,
        suggest: false,
        control: None,
        also_changes: None,
        companion: false,
    })
}

const NUMBERING_FOLLOW_UP: &str = "retaining numbering definitions for batches is a follow-up";

const DISPLACED_OPAQUE: &str =
    "saving would move an opaque XML block past the blocks that follow it";

fn opaque_restorations(
    source: &SourceMetadata,
    story: &StoryView,
    removed: &[String],
) -> Vec<Restoration> {
    let alive: std::collections::HashSet<&str> = story
        .paragraphs
        .iter()
        .map(|paragraph| paragraph.para_id.as_str())
        .filter(|id| !removed.iter().any(|removed| removed == id))
        .collect();
    source.opaque_restorations(&story.story, |id| alive.contains(id))
}

/// The paragraph the save projection restores each raw XML block of `story` in front of once
/// `removed` is gone. Refuses when a block would be restored past other blocks, or only by
/// position, which shifts with unrelated paragraph counts.
fn opaque_anchors(
    source: &SourceMetadata,
    story: &StoryView,
    removed: &[String],
    target: &EditTarget,
) -> Result<Vec<String>, EditFailure> {
    opaque_restorations(source, story, removed)
        .into_iter()
        .map(|restoration| match restoration {
            Restoration::Before(id) => Ok(id),
            Restoration::Displaced => Err(unsupported(DISPLACED_OPAQUE, target)),
            Restoration::Unanchored => Err(unsupported(
                "an opaque XML block in this story would lose the paragraph it is restored before",
                target,
            )),
        })
        .collect()
}

/// Refuses changing `story` when saving it or a story owning it, which the save projection
/// re-projects with it, would move a raw XML block past the blocks after it.
fn check_opaque_order<T: ReadTxn>(
    views: &mut Views<'_, T>,
    source: Option<&SourceMetadata>,
    story: &str,
    target: &EditTarget,
) -> Result<(), EditFailure> {
    let Some(source) = source else {
        return Ok(());
    };
    let ownership = views.ownership();
    let owners = ownership
        .chain(story)
        .map_err(|(code, message)| failure(code, message, Some(target.clone())))?;
    for story in std::iter::once(story).chain(owners.iter().map(|owner| owner.parent.as_str())) {
        if views
            .story(story, EditTextView::Accepted)
            .is_some_and(|view| {
                opaque_restorations(source, &view, &[])
                    .iter()
                    .any(|restoration| matches!(restoration, Restoration::Displaced))
            })
        {
            return Err(unsupported(DISPLACED_OPAQUE, target));
        }
    }
    Ok(())
}

fn bookmarks_balanced<'a>(
    paragraphs: impl Iterator<Item = &'a crate::target::ParagraphView>,
) -> bool {
    let mut open: Vec<String> = Vec::new();
    let mut closed: Vec<String> = Vec::new();
    for paragraph in paragraphs {
        let Some(yrs::Any::Array(bookmarks)) = paragraph.mark.properties.get("bookmarks") else {
            continue;
        };
        for bookmark in bookmarks.iter() {
            let yrs::Any::Map(bookmark) = bookmark else {
                continue;
            };
            let id = bookmark
                .get("id")
                .map(|id| format!("{id:?}"))
                .unwrap_or_default();
            match bookmark.get("kind") {
                Some(yrs::Any::String(kind)) if kind.as_ref() == "start" => open.push(id),
                Some(yrs::Any::String(kind)) if kind.as_ref() == "end" => closed.push(id),
                _ => {}
            }
        }
    }
    open.sort();
    closed.sort();
    open == closed
}

fn unlinked_toc_entry_ids<T: ReadTxn>(openers: &[ParagraphView], txn: &T) -> BTreeSet<String> {
    let mut entries = BTreeSet::new();
    for (kind, field) in openers.iter().flat_map(|paragraph| &paragraph.embeds) {
        let Some(field) = field.as_ref().filter(|_| kind == "field") else {
            continue;
        };
        if crate::map_string(field, txn, "spanningFieldProjection").as_deref()
            != Some("unlinkedToc")
        {
            continue;
        }
        let Some(Out::Any(Any::Array(blocks))) = field.get(txn, "fieldSpanBlocks") else {
            continue;
        };
        entries.extend(blocks.iter().filter_map(|block| match block {
            Any::String(id) => Some(id.to_string()),
            _ => None,
        }));
    }
    entries
}

fn plan_delete_paragraphs<T: ReadTxn>(
    views: &mut Views<'_, T>,
    source: Option<&SourceMetadata>,
    index: u32,
    step: &EditStep,
    story_id: &str,
    first_para_id: &str,
    last_para_id: &str,
) -> Result<Planned, EditFailure> {
    let requested = EditTarget::Paragraphs {
        story: story_id.to_owned(),
        first_para_id: first_para_id.to_owned(),
        last_para_id: last_para_id.to_owned(),
    };
    let lookup = |views: &mut Views<'_, T>, para_id: &str| {
        views
            .paragraph(
                &ParagraphTarget {
                    story: story_id.to_owned(),
                    para_id: para_id.to_owned(),
                },
                EditTextView::Accepted,
            )
            .map_err(|mut failure| {
                failure.target = Some(Box::new(requested.clone()));
                failure
            })
    };
    let (story, first) = lookup(views, first_para_id)?;
    let (_, last) = lookup(views, last_para_id)?;
    if last < first {
        return Err(invalid("the last paragraph precedes the first", &requested));
    }
    let span = &story.paragraphs[first..=last];
    let joined: Vec<&str> = span
        .iter()
        .map(|paragraph| paragraph.text.as_str())
        .collect();
    guard(&step.expect, &joined.join("\n"), &requested)?;
    views.check_story_writable(story_id, &requested)?;
    refuse_suggestion(step, &requested)?;
    if let Some(offset) = (first..=last).find(|index| {
        story.structurally_revised(*index)
            || story.paragraphs[*index].has_revisions()
            || story.paragraphs[*index].has_suggested_formatting()
    }) {
        return Err(revision_conflict(
            format!(
                "paragraph {:?} carries a tracked change",
                story.paragraphs[offset].para_id
            ),
            &requested,
        ));
    }
    let source = require_source(source, &requested)?;
    check_opaque_order(views, Some(source), story_id, &requested)?;
    if first == 0 && last + 1 == story.paragraphs.len() {
        return Err(unsupported(
            "a story must keep at least one paragraph",
            &requested,
        ));
    }
    let head = &story.paragraphs[first];
    if last + 1 == story.paragraphs.len() && head.node_start > head.start {
        return Err(unsupported(
            "deleting the final paragraphs would leave a block at the end of the story",
            &requested,
        ));
    }
    let mut toc_entries = None;
    for (offset, paragraph) in span.iter().enumerate() {
        if offset > 0 && paragraph.node_start > paragraph.start {
            return Err(unsupported(
                "the span contains a table, content control or break block",
                &requested,
            ));
        }
        if let Some((kind, _)) = paragraph.embeds.iter().find(|(kind, field)| {
            let linked_page_reference = field
                .as_ref()
                .is_some_and(|field| field.contains_key(views.txn(), crate::seed::LINK_RUNS));
            if matches!(kind.as_str(), "break" | "image") || linked_page_reference {
                return false;
            }
            let local_page_reference = kind == "field"
                && paragraph.embeds.len() == 1
                && field.as_ref().is_some_and(|field| {
                    crate::map_string(field, views.txn(), "fieldType").as_deref() == Some("PAGEREF")
                        && toc_entries
                            .get_or_insert_with(|| {
                                unlinked_toc_entry_ids(&story.paragraphs[..first], views.txn())
                            })
                            .contains(&paragraph.para_id)
                        && crate::map_string(field, views.txn(), "fieldData")
                            .and_then(|data| serde_json::from_str::<Value>(&data).ok())
                            .is_some_and(|data| is_closed_pageref(&data))
                });
            !local_page_reference
        }) {
            return Err(unsupported(
                format!("deleting the span would destroy a {kind:?} embed"),
                &requested,
            ));
        }
        if paragraph.mark.section() {
            return Err(unsupported("the span contains a section break", &requested));
        }
    }
    let ids: Vec<String> = span
        .iter()
        .map(|paragraph| paragraph.para_id.clone())
        .collect();
    let anchors = opaque_anchors(source, &story, &[], &requested)?;
    if anchors
        .iter()
        .any(|held| held != &head.para_id && ids.contains(held))
    {
        return Err(unsupported("the span contains an opaque block", &requested));
    }
    let follower = story
        .paragraphs
        .get(last + 1)
        .filter(|next| next.node_start == next.start);
    if opaque_anchors(source, &story, &ids, &requested)?
        .iter()
        .zip(&anchors)
        .any(|(moved, held)| moved != held && follower.is_none_or(|next| moved != &next.para_id))
    {
        return Err(unsupported(
            "deleting the span would move an opaque block past other content",
            &requested,
        ));
    }
    if !bookmarks_balanced(span.iter()) {
        return Err(unsupported(
            "a bookmark crosses the span boundary",
            &requested,
        ));
    }
    let bound = field_result_blocks(&story, views.txn());
    if span
        .iter()
        .any(|paragraph| bound.contains(&paragraph.para_id))
    {
        return Err(unsupported(
            "the span holds a field's cached result",
            &requested,
        ));
    }
    let (start, end) = (head.node_start, story.paragraphs[last].pilcrow + 1);
    if comment_spans(views.txn(), story_id)
        .into_iter()
        .any(|(from, to)| from < end && to > start)
    {
        return Err(unsupported("a comment is anchored in the span", &requested));
    }
    Ok(Planned {
        index,
        story: story_id.to_owned(),
        target: requested,
        claims: vec![
            Claim::Span(start, end),
            Claim::Point(start),
            Claim::Point(end),
        ],
        touched: ids.clone(),
        exclusive: true,
        effect: Some(Effect::RemoveParagraphs { start, end }),
        shape: Shape::Raw { start, len: 0 },
        removed: ids,
        new_paragraph_count: 0,
        suggest: false,
        control: None,
        also_changes: None,
        companion: false,
    })
}

fn defines_numbering(properties: &[(String, yrs::Any)]) -> bool {
    properties.iter().any(|(key, value)| {
        key == "numPr"
            && matches!(value, yrs::Any::Map(num_pr)
                if crate::bridge::map_number(num_pr, "numId").is_some_and(|id| id != 0.0))
    })
}

/// Discard style numbering with no nonzero `numId`; retain actual numbered styles.
fn settle_style_numbering(properties: &mut Vec<(String, yrs::Any)>) -> bool {
    if defines_numbering(properties) {
        return true;
    }
    properties.retain(|(key, _)| !matches!(key.as_str(), "numPr" | "numPrFromStyle"));
    false
}

fn plan_style<T: ReadTxn>(
    views: &mut Views<'_, T>,
    source: Option<&SourceMetadata>,
    index: u32,
    step: &EditStep,
    target: &ParagraphTarget,
    style_id: &str,
) -> Result<Planned, EditFailure> {
    let requested = EditTarget::Paragraph(target.clone());
    let (story, paragraph_index) = views.paragraph(target, EditTextView::Accepted)?;
    let paragraph = &story.paragraphs[paragraph_index];
    guard(&step.expect, &paragraph.text, &requested)?;
    views.check_story_writable(&target.story, &requested)?;
    refuse_suggestion(step, &requested)?;
    if story.structurally_revised(paragraph_index)
        || paragraph.has_revisions()
        || paragraph.has_suggested_formatting()
    {
        return Err(revision_conflict(
            "the paragraph carries a tracked change",
            &requested,
        ));
    }
    let source = require_source(source, &requested)?;
    check_opaque_order(views, Some(source), &target.story, &requested)?;
    if !source.has_paragraph_style(style_id) {
        return Err(invalid(
            format!("style {style_id:?} is not a paragraph style of this document"),
            &requested,
        ));
    }
    let mut next = source
        .styled_paragraph(Some(style_id))
        .map_err(|message| invalid(message, &requested))?;
    if settle_style_numbering(&mut next.properties) {
        return Err(unsupported(
            format!(
                "style {style_id:?} defines list numbering; set_paragraph_style cannot apply a numbered style yet"
            ),
            &requested,
        ));
    }
    let previous = source
        .styled_paragraph(paragraph.mark.style_id().as_deref())
        .map_err(|message| invalid(message, &requested))?;
    let text = story_ref(views.txn(), &target.story).map_err(|error| {
        failure(
            EditFailureCode::MissingTarget,
            error.to_string(),
            Some(requested.clone()),
        )
    })?;
    let chunks = views
        .doc()
        .chunk_snapshot(&target.story, &text, views.txn());
    let plan = plan_paragraph_style(
        &chunks,
        &paragraph.para_id,
        paragraph.pilcrow,
        paragraph.node_start,
        &paragraph.mark.properties,
        &previous,
        &next,
        style_id,
        source,
        &target.story,
        &text,
        views.txn(),
    )
    .map_err(|message| unsupported(message, &requested))?;
    Ok(Planned {
        index,
        story: target.story.clone(),
        target: requested,
        claims: Vec::new(),
        touched: vec![paragraph.para_id.clone()],
        exclusive: true,
        effect: (!plan.is_empty()).then_some(Effect::Style(plan)),
        shape: Shape::Paragraph(paragraph.para_id.clone()),
        removed: Vec::new(),
        new_paragraph_count: 0,
        suggest: false,
        control: None,
        also_changes: None,
        companion: false,
    })
}

fn control_failure(
    code: EditFailureCode,
    reason: EditFailureReason,
    message: impl Into<String>,
    target: &EditTarget,
) -> EditFailure {
    failure(code, message.into(), Some(target.clone())).because(reason)
}

/// The one control `selector` names in the complete inventory, independent of read filters.
fn resolve_control<'a>(
    inventory: &'a crate::content_controls::Inventory,
    selector: &ContentControlSelector,
    target: &EditTarget,
) -> Result<(usize, &'a ControlRecord), EditFailure> {
    let addressable = || {
        inventory
            .records
            .iter()
            .enumerate()
            .filter(|(_, record)| !record.alias)
    };
    let (matches, missing, ambiguous, named): (Vec<(usize, &ControlRecord)>, _, _, String) =
        match selector {
            ContentControlSelector::Id { control_id } => (
                addressable()
                    .filter(|(_, record)| record.id() == control_id)
                    .collect(),
                EditFailureReason::MissingControl,
                EditFailureReason::AmbiguousControlId,
                format!("control id {control_id:?}"),
            ),
            ContentControlSelector::Tag { tag } => (
                addressable()
                    .filter(|(_, record)| {
                        record.control.metadata.tag.as_deref() == Some(tag.as_str())
                    })
                    .collect(),
                EditFailureReason::MissingTag,
                EditFailureReason::AmbiguousTag,
                format!("tag {tag:?}"),
            ),
            ContentControlSelector::OoxmlId { ooxml_id } => (
                addressable()
                    .filter(|(_, record)| {
                        record.control.metadata.ooxml_id.as_deref() == Some(ooxml_id.as_str())
                    })
                    .collect(),
                EditFailureReason::MissingOoxmlId,
                EditFailureReason::AmbiguousOoxmlId,
                format!("w:id {ooxml_id:?}"),
            ),
        };
    if inventory.unidentified && !matches!(selector, ContentControlSelector::Id { .. }) {
        return Err(control_failure(
            EditFailureCode::Unsupported,
            EditFailureReason::ProvenanceUnavailable,
            format!(
                "content controls may exist that this session cannot see, so {named} cannot be shown to be unique"
            ),
            target,
        ));
    }
    match matches.as_slice() {
        [] => Err(control_failure(
            EditFailureCode::MissingTarget,
            missing,
            format!("no content control has {named}"),
            target,
        )),
        [found] => Ok(*found),
        many => Err(control_failure(
            EditFailureCode::AmbiguousTarget,
            ambiguous,
            format!("{} content controls have {named}", many.len()),
            target,
        )),
    }
}

/// The parsed `w:rPr` of a control's own properties.
fn control_run_properties(payload: &HashMap<String, yrs::Any>) -> Option<Value> {
    if let Some(yrs::Any::String(json)) = payload.get("propertiesJson") {
        return serde_json::from_str::<Value>(json)
            .ok()?
            .get("runProperties")
            .cloned();
    }
    let yrs::Any::String(raw) = payload.get("rawPropertiesXml")? else {
        return None;
    };
    serde_json::to_value(
        docx_parse::parse_sdt_properties_xml(raw)
            .ok()?
            .run_properties?,
    )
    .ok()
}

/// What a content-control step writes.
#[derive(Clone, Copy)]
enum ControlEdit<'a> {
    Text(&'a str),
    Checkbox(bool),
}

fn plan_control<T: ReadTxn>(
    views: &mut Views<'_, T>,
    source: Option<&SourceMetadata>,
    index: u32,
    step: &EditStep,
    selector: &ContentControlSelector,
    edit: ControlEdit<'_>,
) -> Result<Vec<Planned>, EditFailure> {
    let requested = EditTarget::ContentControl {
        selector: selector.clone(),
    };
    let inventory = views.controls()?;
    let (position, record) = resolve_control(&inventory, selector, &requested)?;
    let control = &record.control;
    let resolved = EditTarget::ContentControl {
        selector: ContentControlSelector::Id {
            control_id: record.id().to_owned(),
        },
    };
    let refuse = |code: EditFailureCode, reason: EditFailureReason, message: &str| {
        control_failure(code, reason, message, &resolved)
    };
    let current = match &control.value {
        ControlValue::Text { text } => Some(text.as_str()),
        ControlValue::Checkbox { .. } | ControlValue::Unavailable { .. } => None,
    };
    if matches!(edit, ControlEdit::Checkbox(_)) && step.expect.is_some() {
        return Err(invalid(
            "checkbox steps do not take expect".to_owned(),
            &requested,
        ));
    }
    if let Some(expected) = &step.expect
        && !(matches!(edit, ControlEdit::Text(_)) && control.metadata.control_type == "checkbox")
        && current != Some(expected.text.as_str())
    {
        return Err(failure(
            EditFailureCode::ContentMismatch,
            match current {
                Some(actual) => format!(
                    "the control reads {actual:?}, not the expected {:?}",
                    expected.text
                ),
                None => "the control has no text value to compare".to_owned(),
            },
            Some(resolved.clone()),
        ));
    }
    if step.suggest.is_some() {
        return Err(refuse(
            EditFailureCode::Unsupported,
            EditFailureReason::UnsupportedSuggestion,
            "filling a content control cannot be recorded as a tracked change",
        ));
    }
    if matches!(record.site, Site::Source) {
        return Err(refuse(
            EditFailureCode::Unsupported,
            EditFailureReason::UnsupportedStory,
            "the control lives in source content the session does not edit",
        ));
    }
    let control_type = control.metadata.control_type.as_str();
    match edit {
        ControlEdit::Text(_) if !matches!(control_type, "plainText" | "richText") => {
            return Err(refuse(
                EditFailureCode::Unsupported,
                EditFailureReason::UnsupportedControlType,
                &format!("{control_type} controls are not filled with text"),
            ));
        }
        ControlEdit::Checkbox(_) if control_type != "checkbox" => {
            return Err(refuse(
                EditFailureCode::Unsupported,
                EditFailureReason::UnsupportedControlType,
                &format!("{control_type} controls are not checkboxes"),
            ));
        }
        _ => {}
    }
    if control.metadata.data_bound {
        return Err(refuse(
            EditFailureCode::Unsupported,
            EditFailureReason::BoundControl,
            "the control is bound to custom XML data",
        ));
    }
    if !control.effective_lock.known {
        return Err(refuse(
            EditFailureCode::Unsupported,
            EditFailureReason::UnknownLock,
            "the control or a control containing it carries an unknown lock",
        ));
    }
    if inventory.divergent.contains(&position) {
        return Err(refuse(
            EditFailureCode::Unsupported,
            EditFailureReason::UnsupportedStory,
            "another story reads the control's part but now holds different controls, so a fill cannot keep both in step",
        ));
    }
    if record
        .safety
        .as_ref()
        .is_some_and(|safety| safety.uncertain)
    {
        return Err(refuse(
            EditFailureCode::Unsupported,
            EditFailureReason::UnknownLock,
            "the control's lock or data binding cannot be read reliably from its XML",
        ));
    }
    let locked = match edit {
        ControlEdit::Text(_) => control.effective_lock.content,
        ControlEdit::Checkbox(_) => match ancestor_lock(&inventory, record) {
            AncestorLock::Bound => {
                return Err(refuse(
                    EditFailureCode::Unsupported,
                    EditFailureReason::BoundControl,
                    "a control containing it is bound to custom XML data",
                ));
            }
            AncestorLock::Unreadable => {
                return Err(refuse(
                    EditFailureCode::Unsupported,
                    EditFailureReason::UnknownLock,
                    "the lock or data binding of a control containing it cannot be read reliably from its XML",
                ));
            }
            AncestorLock::Locked => true,
            AncestorLock::Open => lock_state(control.metadata.lock.as_deref()).0,
        },
    };
    if locked {
        return Err(refuse(
            EditFailureCode::LockedTarget,
            EditFailureReason::ContentLocked,
            "the control's content is locked",
        ));
    }
    let nested = match edit {
        ControlEdit::Text(_) => control.parent_control_id.is_some() || record.children,
        ControlEdit::Checkbox(_) => record.children,
    };
    if nested {
        return Err(refuse(
            EditFailureCode::Unsupported,
            EditFailureReason::NestedControls,
            "controls nested in or containing other controls are not filled",
        ));
    }
    let source = source.ok_or_else(|| {
        refuse(
            EditFailureCode::Unsupported,
            EditFailureReason::ProvenanceUnavailable,
            "filling a control needs a document opened from DOCX bytes in this session",
        )
    })?;
    match &record.safety {
        None => {
            return Err(refuse(
                EditFailureCode::Unsupported,
                EditFailureReason::ProvenanceUnavailable,
                "the control could not be matched to its source content, so a fill cannot be shown to be safe",
            ));
        }
        Some(safety) if safety.revisions => {
            return Err(revision_conflict(
                "the control's source content carries tracked changes",
                &resolved,
            ));
        }
        Some(safety) if !safety.safe() => {
            return Err(refuse(
                EditFailureCode::Unsupported,
                EditFailureReason::UnsupportedChildren,
                &format!(
                    "the control holds {} that a text fill would destroy",
                    safety.unsupported.join(", ")
                ),
            ));
        }
        Some(_) => {}
    }
    if record.stamped
        || matches!(
            control.value,
            ControlValue::Unavailable {
                reason: ValueUnavailable::TrackedRevisions
            }
        )
    {
        return Err(revision_conflict(
            "the control carries a tracked change",
            &resolved,
        ));
    }
    if matches!(
        control.value,
        ControlValue::Unavailable {
            reason: ValueUnavailable::NonTextContent
        }
    ) {
        return Err(refuse(
            EditFailureCode::Unsupported,
            EditFailureReason::UnsupportedChildren,
            "the control holds content other than text, tabs and line breaks",
        ));
    }
    let text = match edit {
        ControlEdit::Text(text) => text,
        ControlEdit::Checkbox(checked) => {
            return plan_checkboxes(
                views, source, index, &inventory, position, resolved, checked,
            );
        }
    };
    let allow_breaks =
        control.metadata.control_type == "richText" || control.multi_line == Some(true);
    let text = fill_text(text, allow_breaks).map_err(|refusal| match refusal {
        TextRefusal::Invalid(message) => refuse(
            EditFailureCode::InvalidStep,
            EditFailureReason::InvalidText,
            &message,
        ),
        TextRefusal::Multiline => refuse(
            EditFailureCode::InvalidStep,
            EditFailureReason::MultilineNotAllowed,
            "the plain-text control does not accept line breaks",
        ),
    })?;
    let copies = inventory.companions.get(&position).into_iter().flatten();
    let mut planned = Vec::new();
    for (copy, target) in std::iter::once(record)
        .chain(copies.map(|copy| &inventory.records[*copy]))
        .enumerate()
    {
        let patch = property_patch(&target.payload).map_err(|message| {
            failure(
                EditFailureCode::Unsupported,
                message,
                Some(resolved.clone()),
            )
        })?;
        let unchanged = match &target.control.value {
            ControlValue::Text { text: current } => *current == text,
            ControlValue::Checkbox { .. } | ControlValue::Unavailable { .. } => false,
        };
        let fill = Fill {
            index,
            record: target,
            resolved: resolved.clone(),
            source,
            unchanged,
            text: text.clone(),
            patch,
            drop_value: target
                .payload
                .get("value")
                .is_some_and(|value| !matches!(value, yrs::Any::Null | yrs::Any::Undefined)),
        };
        let mut step = match &target.site {
            Site::Inline { raw, para_id } => plan_inline_fill(views, fill, *raw, para_id),
            Site::Block { raw, child } => plan_block_fill(views, fill, *raw, child),
            Site::Nested | Site::Source => Err(fill.refuse(
                EditFailureCode::Unsupported,
                EditFailureReason::NestedControls,
                "the control cannot be filled",
            )),
        }?;
        step.companion = copy > 0;
        planned.push(step);
    }
    Ok(planned)
}

/// A fill whose target, guard and text passed the checks both placements share.
struct Fill<'a> {
    index: u32,
    record: &'a ControlRecord,
    resolved: EditTarget,
    source: &'a SourceMetadata,
    text: String,
    patch: Vec<(String, yrs::Any)>,
    unchanged: bool,
    drop_value: bool,
}

impl Fill<'_> {
    fn refuse(
        &self,
        code: EditFailureCode,
        reason: EditFailureReason,
        message: &str,
    ) -> EditFailure {
        control_failure(code, reason, message, &self.resolved)
    }

    /// The formatting typed text takes in a paragraph of `style` inside this control.
    fn control_run(&self, style: Option<&str>) -> Result<Vec<(String, yrs::Any)>, EditFailure> {
        self.source
            .control_run(style, control_run_properties(&self.record.payload).as_ref())
            .map_err(|message| invalid(message, &self.resolved))
    }

    fn placeholder(&self) -> bool {
        self.record.control.metadata.showing_placeholder
    }

    fn writable<T: ReadTxn>(
        &self,
        views: &mut Views<'_, T>,
        story: &str,
    ) -> Result<(), EditFailure> {
        views
            .check_story_writable(story, &self.resolved)
            .map_err(|failure| match failure.code {
                EditFailureCode::LockedTarget => failure.because(EditFailureReason::ContentLocked),
                _ => failure,
            })?;
        check_opaque_order(views, Some(self.source), story, &self.resolved)
    }

    fn resolved_control(&self) -> Option<ResolvedControl> {
        Some(ResolvedControl {
            control_id: self.record.id().to_owned(),
            anchor: self.record.control.anchor.clone(),
        })
    }
}

/// An inline fill replaces the control embed's frozen content in place.
fn plan_inline_fill<T: ReadTxn>(
    views: &mut Views<'_, T>,
    fill: Fill<'_>,
    raw: u32,
    para_id: &str,
) -> Result<Planned, EditFailure> {
    let story = fill.record.story.clone();
    fill.writable(views, &story)?;
    let (view, paragraph) = views.paragraph(
        &ParagraphTarget {
            story: story.clone(),
            para_id: para_id.to_owned(),
        },
        EditTextView::Accepted,
    )?;
    let paragraph = &view.paragraphs[paragraph];
    if paragraph.run_revisions {
        return Err(revision_conflict(
            "the paragraph's runs carry tracked formatting changes",
            &fill.resolved,
        ));
    }
    let content = if fill.unchanged {
        None
    } else {
        let first = content_items(&fill.record.payload)
            .iter()
            .filter_map(|item| match item {
                yrs::Any::Map(item) => Some(item),
                _ => None,
            })
            .find(|item| {
                matches!(item.get("kind"), Some(yrs::Any::String(kind)) if kind.as_ref() == "text")
            });
        let attrs = match first {
            Some(item) if !fill.placeholder() && !item_stamped(item) => match item.get("attrs") {
                Some(yrs::Any::Map(attrs)) => formatting(attrs),
                _ => Vec::new(),
            },
            _ => fill.control_run(paragraph.mark.style_id().as_deref())?,
        };
        Some(inline_content(&fill.text, &attrs))
    };
    let control = fill.resolved_control();
    let effect = (content.is_some() || !fill.patch.is_empty() || fill.drop_value).then(|| {
        Effect::Control(ControlFill::Inline {
            raw,
            content,
            drop_value: fill.drop_value,
            patch: fill.patch,
        })
    });
    Ok(Planned {
        index: fill.index,
        story,
        target: fill.resolved,
        claims: vec![Claim::Span(raw, raw + 1)],
        touched: vec![para_id.to_owned()],
        exclusive: false,
        effect,
        shape: Shape::Raw { start: raw, len: 1 },
        removed: Vec::new(),
        new_paragraph_count: 0,
        suggest: false,
        control,
        also_changes: None,
        companion: false,
    })
}

/// What the controls around a box say about changing its value.
enum AncestorLock {
    Open,
    Locked,
    Bound,
    /// One of them has a lock or data binding its XML and the parser disagree on.
    Unreadable,
}

/// A group control's lock protects the content around the controls it holds, not their values,
/// so a box inside one can be ticked, as in Word; an ancestor the inventory cannot find locks.
fn ancestor_lock(inventory: &Inventory, record: &ControlRecord) -> AncestorLock {
    let mut parent = record.control.parent_control_id.as_deref();
    while let Some(id) = parent {
        let Some(ancestor) = inventory
            .records
            .iter()
            .find(|candidate| candidate.id() == id)
        else {
            return AncestorLock::Locked;
        };
        let control = &ancestor.control;
        if control.metadata.data_bound {
            return AncestorLock::Bound;
        }
        if ancestor
            .safety
            .as_ref()
            .is_some_and(|safety| safety.uncertain)
        {
            return AncestorLock::Unreadable;
        }
        if lock_state(control.metadata.lock.as_deref()).0
            && control.metadata.control_type != "group"
        {
            return AncestorLock::Locked;
        }
        parent = control.parent_control_id.as_deref();
    }
    AncestorLock::Open
}

/// A `setCheckbox` step: the box and each copy other stories reading its part hold.
fn plan_checkboxes<T: ReadTxn>(
    views: &mut Views<'_, T>,
    source: &SourceMetadata,
    index: u32,
    inventory: &Inventory,
    position: usize,
    resolved: EditTarget,
    checked: bool,
) -> Result<Vec<Planned>, EditFailure> {
    let copies = inventory.companions.get(&position).into_iter().flatten();
    let mut planned = Vec::new();
    for (copy, target) in std::iter::once(&inventory.records[position])
        .chain(copies.map(|copy| &inventory.records[*copy]))
        .enumerate()
    {
        let mut step = plan_checkbox(views, source, index, target, &resolved, checked)?;
        step.companion = copy > 0;
        planned.push(step);
    }
    Ok(planned)
}

/// Ticks or clears one inline box: its `w14:checked` state in the captured properties and the
/// text of its one glyph run. The glyph renders in the state's font, in the three slots Word
/// writes for it; the run's complex-script font and its other formatting stay as they are.
fn plan_checkbox<T: ReadTxn>(
    views: &mut Views<'_, T>,
    source: &SourceMetadata,
    index: u32,
    record: &ControlRecord,
    resolved: &EditTarget,
    checked: bool,
) -> Result<Planned, EditFailure> {
    let refuse = |code: EditFailureCode, reason: EditFailureReason, message: &str| {
        control_failure(code, reason, message, resolved)
    };
    let unsupported = |message: &str| {
        refuse(
            EditFailureCode::Unsupported,
            EditFailureReason::UnsupportedChildren,
            message,
        )
    };
    let Site::Inline { raw, para_id } = &record.site else {
        return Err(refuse(
            EditFailureCode::Unsupported,
            EditFailureReason::NestedControls,
            "only a checkbox embedded in a paragraph can be set",
        ));
    };
    if record.control.metadata.showing_placeholder {
        return Err(unsupported("the checkbox shows its placeholder"));
    }
    let payload = &record.payload;
    let unreadable = |message: String| {
        refuse(
            EditFailureCode::Unsupported,
            EditFailureReason::UnsupportedControlType,
            &format!("the checkbox state cannot be read: {message}"),
        )
    };
    let Some(yrs::Any::String(raw_properties)) = payload.get("rawPropertiesXml") else {
        return Err(unreadable("its properties were not captured".to_owned()));
    };
    let captured = docx_parse::checkbox_checked_xml(raw_properties)
        .map_err(|error| unreadable(error.to_string()))?;
    if payload.get("checked") != Some(&yrs::Any::Bool(captured)) {
        return Err(unreadable(
            "its captured properties and its parsed state disagree".to_owned(),
        ));
    }
    let raw_properties = docx_parse::set_checkbox_checked_xml(raw_properties, checked)
        .map_err(|error| unreadable(error.to_string()))?;
    let Some(yrs::Any::String(json)) = payload.get("propertiesJson") else {
        return Err(unreadable("its properties were not captured".to_owned()));
    };
    let mut properties: Value =
        serde_json::from_str(json).map_err(|error| unreadable(error.to_string()))?;
    let (target_state, other_state) = if checked {
        ("checkedState", "uncheckedState")
    } else {
        ("uncheckedState", "checkedState")
    };
    let state = properties.get(target_state);
    let code = state
        .and_then(|state| state.get("value"))
        .and_then(Value::as_str)
        .unwrap_or(if checked { "2612" } else { "2610" });
    let glyph = u32::from_str_radix(code, 16)
        .ok()
        .and_then(char::from_u32)
        .filter(|glyph| !unsupported_char(*glyph) && !matches!(glyph, '\t' | '\n' | '\r'))
        .ok_or_else(|| unreadable(format!("{code:?} is not a glyph's character code")))?;
    let font = state
        .and_then(|state| state.get("font"))
        .and_then(Value::as_str)
        .filter(|font| !font.is_empty());
    let other_has_font = properties
        .get(other_state)
        .and_then(|state| state.get("font"))
        .and_then(Value::as_str)
        .is_some_and(|font| !font.is_empty());
    let [yrs::Any::Map(run)] = content_items(payload) else {
        return Err(unsupported("the checkbox glyph is not one text run"));
    };
    let one_character = |text: &str| text.chars().count() == 1;
    if !matches!(run.get("kind"), Some(yrs::Any::String(kind)) if kind.as_ref() == "text")
        || !matches!(run.get("text"), Some(yrs::Any::String(text)) if one_character(text))
        || item_stamped(run)
    {
        return Err(unsupported("the checkbox glyph is not one text run"));
    }
    let has_value = payload
        .get("value")
        .is_some_and(|value| !matches!(value, yrs::Any::Null | yrs::Any::Undefined));
    let unchanged = checkbox_state(payload) == Some(checked) && !has_value;
    let effect = if unchanged {
        None
    } else {
        if font.is_none() && other_has_font {
            return Err(unreadable(format!("{target_state} names no font")));
        }
        let mut run = (**run).clone();
        run.insert("text".to_owned(), yrs::Any::from(glyph.to_string()));
        if let Some(font) = font {
            let mut attrs = match run.get("attrs") {
                Some(yrs::Any::Map(attrs)) => (**attrs).clone(),
                _ => HashMap::new(),
            };
            let named = yrs::Any::from(font);
            let mut family = match attrs.get("fontFamily") {
                Some(yrs::Any::Map(family)) => (**family).clone(),
                _ => HashMap::new(),
            };
            let mut changed = false;
            for (slot, theme) in [
                ("ascii", "asciiTheme"),
                ("hAnsi", "hAnsiTheme"),
                ("eastAsia", "eastAsiaTheme"),
            ] {
                if family.get(slot) != Some(&named) {
                    family.insert(slot.to_owned(), named.clone());
                    changed = true;
                }
                let themed = family
                    .get(theme)
                    .is_some_and(|font| !matches!(font, yrs::Any::Null | yrs::Any::Undefined));
                if themed {
                    family.remove(theme);
                    changed = true;
                }
            }
            if changed {
                attrs.insert("fontFamily".to_owned(), yrs::Any::from(family));
                run.insert("attrs".to_owned(), yrs::Any::from(attrs));
            }
        }
        if let Some(object) = properties.as_object_mut() {
            object.insert("checked".to_owned(), Value::Bool(checked));
            if let Some(Value::Object(state)) = object.get_mut("controlState") {
                state.insert("checked".to_owned(), Value::Bool(checked));
            }
            object.insert(
                "rawPropertiesXml".to_owned(),
                Value::String(raw_properties.clone()),
            );
        }
        let mut patch = vec![
            ("checked".to_owned(), yrs::Any::Bool(checked)),
            (
                "rawPropertiesXml".to_owned(),
                yrs::Any::from(raw_properties),
            ),
            (
                "propertiesJson".to_owned(),
                yrs::Any::from(
                    serde_json::to_string(&properties)
                        .map_err(|error| unreadable(error.to_string()))?,
                ),
            ),
        ];
        let drop_value = payload
            .get("value")
            .is_some_and(|value| !matches!(value, yrs::Any::Null | yrs::Any::Undefined));
        if drop_value {
            patch.push(("value".to_owned(), yrs::Any::Null));
        }
        Some(Effect::Control(ControlFill::Inline {
            raw: *raw,
            content: Some(yrs::Any::from(vec![yrs::Any::from(run)])),
            drop_value,
            patch,
        }))
    };
    let story = record.story.clone();
    views
        .check_story_settable(&story, resolved)
        .map_err(|failure| match failure.code {
            EditFailureCode::LockedTarget => failure.because(EditFailureReason::ContentLocked),
            _ => failure,
        })?;
    check_opaque_order(views, Some(source), &story, resolved)?;
    let (view, paragraph) = views.paragraph(
        &ParagraphTarget {
            story: story.clone(),
            para_id: para_id.clone(),
        },
        EditTextView::Accepted,
    )?;
    if view.paragraphs[paragraph].run_revisions {
        return Err(revision_conflict(
            "the paragraph's runs carry tracked formatting changes",
            resolved,
        ));
    }
    Ok(Planned {
        index,
        story,
        target: resolved.clone(),
        claims: vec![Claim::Span(*raw, raw + 1)],
        touched: vec![para_id.clone()],
        exclusive: false,
        effect,
        shape: Shape::Raw {
            start: *raw,
            len: 1,
        },
        removed: Vec::new(),
        new_paragraph_count: 0,
        suggest: false,
        control: Some(ResolvedControl {
            control_id: record.id().to_owned(),
            anchor: record.control.anchor.clone(),
        }),
        also_changes: None,
        companion: false,
    })
}

/// A block fill rewrites the control's child story: surviving paragraphs keep their ids and
/// properties, extra ones take the first paragraph's style defaults. A rich-text control takes a
/// paragraph per line; a plain-text control holds its lines as line breaks in one paragraph.
fn plan_block_fill<T: ReadTxn>(
    views: &mut Views<'_, T>,
    fill: Fill<'_>,
    raw: u32,
    child: &str,
) -> Result<Planned, EditFailure> {
    fill.writable(views, child)?;
    let unsupported = |message: &str| {
        fill.refuse(
            EditFailureCode::Unsupported,
            EditFailureReason::UnsupportedChildren,
            message,
        )
    };
    let view = views
        .story(child, EditTextView::Accepted)
        .ok_or_else(|| unsupported("the control's story was not found"))?;
    if !fill.source.opaque_restorations(child, |_| true).is_empty() {
        return Err(unsupported("the control holds raw XML blocks"));
    }
    for (position, paragraph) in view.paragraphs.iter().enumerate() {
        if view.structurally_revised(position)
            || paragraph.has_revisions()
            || paragraph.has_suggested_formatting()
        {
            return Err(revision_conflict(
                "a paragraph of the control carries a tracked change",
                &fill.resolved,
            ));
        }
        if paragraph.node_start > paragraph.start {
            return Err(unsupported(
                "the control holds a table, a nested control or a break block",
            ));
        }
        if let Some((kind, _)) = paragraph.embeds.iter().find(|(kind, _)| kind != "break") {
            return Err(unsupported(&format!("the control holds a {kind:?} embed")));
        }
        if paragraph.mark.section() {
            return Err(unsupported("the control holds a section break"));
        }
        if matches!(paragraph.mark.properties.get("bookmarks"), Some(yrs::Any::Array(bookmarks)) if !bookmarks.is_empty())
        {
            return Err(unsupported("the control holds a bookmark"));
        }
    }
    let bound = field_result_blocks(&view, views.txn());
    if view
        .paragraphs
        .iter()
        .any(|paragraph| bound.contains(&paragraph.para_id))
    {
        return Err(unsupported("the control holds a field's cached result"));
    }
    if !comment_spans(views.txn(), child).is_empty() {
        return Err(unsupported("a comment is anchored in the control"));
    }
    let (Some(first), Some(last)) = (view.paragraphs.first(), view.paragraphs.last()) else {
        return Err(unsupported("the control's story holds no paragraph"));
    };
    let rich = fill.record.control.metadata.control_type == "richText";
    let lines: Vec<&str> = if rich {
        fill.text.split('\n').collect()
    } else {
        vec![fill.text.as_str()]
    };
    if lines.len().saturating_sub(view.paragraphs.len()) > MAX_INSERTED_PARAGRAPHS {
        return Err(failure(
            EditFailureCode::LimitExceeded,
            format!("a batch inserts at most {MAX_INSERTED_PARAGRAPHS} paragraphs"),
            Some(fill.resolved.clone()),
        ));
    }
    let text = story_ref(views.txn(), child)
        .map_err(|_| unsupported("the control's story was not found"))?;
    let chunks = views.doc().chunk_snapshot(child, &text, views.txn());
    let first_text = |paragraph: &crate::target::ParagraphView| {
        chunks
            .iter()
            .filter(|chunk| chunk.start >= paragraph.node_start && chunk.end() <= paragraph.pilcrow)
            .find(|chunk| matches!(chunk.kind, crate::ops::ChunkKind::Text(_)))
            .map(|chunk| formatting(&chunk.attrs.clone().into_iter().collect()))
    };
    let baseline = match first_text(first) {
        Some(attrs) if !fill.placeholder() => attrs,
        _ => fill.control_run(first.mark.style_id().as_deref())?,
    };
    let mut paragraphs = Vec::new();
    let mut remove = None;
    let mut insert = None;
    let mut removed = Vec::new();
    let mut new_paragraph_count = 0;
    // A plain-text control holds one paragraph, so equal text still collapses a split one.
    if !fill.unchanged || (!rich && view.paragraphs.len() > 1) {
        for (paragraph, line) in view.paragraphs.iter().zip(&lines) {
            if paragraph.embeds.is_empty() && paragraph.text == *line {
                continue;
            }
            let attrs = match first_text(paragraph) {
                Some(attrs) if !fill.placeholder() => attrs,
                _ => fill.control_run(paragraph.mark.style_id().as_deref())?,
            };
            paragraphs.push(ParagraphFill {
                node_start: paragraph.node_start,
                pilcrow: paragraph.pilcrow,
                text: (*line).to_owned(),
                attrs,
            });
        }
        if lines.len() < view.paragraphs.len() {
            remove = Some((view.paragraphs[lines.len()].start, last.pilcrow + 1));
            removed = view.paragraphs[lines.len()..]
                .iter()
                .map(|paragraph| paragraph.para_id.clone())
                .collect();
        }
        if lines.len() > view.paragraphs.len() {
            let mut styled = fill
                .source
                .styled_paragraph(first.mark.style_id().as_deref())
                .map_err(|message| invalid(message, &fill.resolved))?;
            if settle_style_numbering(&mut styled.properties) {
                return Err(failure(
                    EditFailureCode::Unsupported,
                    format!(
                        "the control's paragraph style defines list numbering, which v1 batches do not apply to new paragraphs; {NUMBERING_FOLLOW_UP}"
                    ),
                    Some(fill.resolved.clone()),
                ));
            }
            let records: Vec<ParagraphRecord> = lines[view.paragraphs.len()..]
                .iter()
                .map(|line| ParagraphRecord {
                    text: (*line).to_owned(),
                    runs: Vec::new(),
                    properties: styled.properties.clone(),
                    run: baseline.clone(),
                })
                .collect();
            new_paragraph_count = records.len() as u32;
            insert = Some((last.pilcrow + 1, records));
        }
    }
    let control = fill.resolved_control();
    let parent = fill.record.story.clone();
    let changes_content = !paragraphs.is_empty() || remove.is_some() || insert.is_some();
    let effect = (changes_content || !fill.patch.is_empty() || fill.drop_value).then(|| {
        Effect::Control(ControlFill::Block {
            parent: parent.clone(),
            raw,
            drop_value: fill.drop_value,
            patch: fill.patch,
            child: child.to_owned(),
            paragraphs,
            remove,
            insert,
        })
    });
    Ok(Planned {
        index: fill.index,
        story: child.to_owned(),
        target: fill.resolved,
        claims: vec![Claim::Span(0, last.pilcrow + 1)],
        touched: view
            .paragraphs
            .iter()
            .map(|paragraph| paragraph.para_id.clone())
            .collect(),
        exclusive: true,
        effect,
        shape: Shape::Story,
        removed,
        new_paragraph_count,
        suggest: false,
        control,
        also_changes: Some(parent),
        companion: false,
    })
}

fn plan_section<T: ReadTxn>(
    views: &mut Views<'_, T>,
    source: Option<&SourceMetadata>,
    index: u32,
    step: &EditStep,
    plan: crate::sections::SectionPlan,
) -> Result<Planned, EditFailure> {
    let story = views.story("body", EditTextView::Accepted).ok_or_else(|| {
        failure(
            EditFailureCode::MissingTarget,
            "body story unavailable".to_owned(),
            None,
        )
    })?;
    let last = story.paragraphs.last().ok_or_else(|| {
        failure(
            EditFailureCode::MissingTarget,
            "body paragraph unavailable".to_owned(),
            None,
        )
    })?;
    let id = match &step.operation {
        EditOperation::SetSectionProperties { section, .. } if section != "final" => {
            section.clone()
        }
        _ => plan
            .paragraphs
            .first()
            .map(|(id, _)| id)
            .unwrap_or(&last.para_id)
            .clone(),
    };
    let target = ParagraphTarget {
        story: "body".to_owned(),
        para_id: id.clone(),
    };
    let requested = EditTarget::Paragraph(target.clone());
    require_source(source, &requested)?;
    refuse_suggestion(step, &requested)?;
    views.check_story_writable("body", &requested)?;
    let mut touched: Vec<String> = plan.paragraphs.iter().map(|(id, _)| id.clone()).collect();
    if plan.final_properties.is_some() {
        touched.push(last.para_id.clone());
    }
    for id in &touched {
        let (story, at) = views.paragraph(
            &ParagraphTarget {
                story: "body".to_owned(),
                para_id: id.clone(),
            },
            EditTextView::Accepted,
        )?;
        if story.structurally_revised(at) || story.paragraphs[at].has_revisions() {
            return Err(revision_conflict(
                "the section boundary carries a tracked change",
                &requested,
            ));
        }
    }
    let (_, at) = views.paragraph(&target, EditTextView::Accepted)?;
    guard(&step.expect, &story.paragraphs[at].text, &requested)?;
    let append = plan.append.is_some();
    let changed = !plan.paragraphs.is_empty() || plan.final_properties.is_some();
    Ok(Planned {
        index,
        story: "body".to_owned(),
        target: requested,
        claims: Vec::new(),
        touched,
        exclusive: true,
        effect: changed.then_some(Effect::Section(plan)),
        shape: Shape::Paragraph(id),
        removed: Vec::new(),
        new_paragraph_count: u32::from(append),
        suggest: false,
        control: None,
        also_changes: None,
        companion: false,
    })
}

fn plan_page_break<T: ReadTxn>(
    views: &mut Views<'_, T>,
    source: Option<&SourceMetadata>,
    index: u32,
    step: &EditStep,
    target: &ParagraphTarget,
) -> Result<Planned, EditFailure> {
    let requested = EditTarget::Paragraph(target.clone());
    refuse_suggestion(step, &requested)?;
    if step.expect.is_some() {
        return Err(invalid("page break steps do not take expect", &requested));
    }
    let (story, slot) = views.paragraph(target, EditTextView::Accepted)?;
    views.check_story_writable(&target.story, &requested)?;
    if target.story != "body" {
        return Err(unsupported(
            "page breaks require a body paragraph",
            &requested,
        ));
    }
    let paragraph = &story.paragraphs[slot];
    if story.structurally_revised(slot)
        || paragraph.has_revisions()
        || paragraph.has_suggested_formatting()
    {
        return Err(revision_conflict(
            "the paragraph carries a tracked change",
            &requested,
        ));
    }
    if field_result_blocks(&story, views.txn()).contains(&paragraph.para_id) {
        return Err(unsupported(
            "the paragraph holds a field's cached result",
            &requested,
        ));
    }
    let source = require_source(source, &requested)?;
    opaque_anchors(source, &story, &[], &requested)?;
    let text = story_ref(views.txn(), &target.story)
        .map_err(|error| unsupported(error.to_string(), &requested))?;
    if story
        .paragraphs
        .last()
        .is_none_or(|last| last.pilcrow + 1 != text.len(views.txn()))
    {
        return Err(unsupported(
            "the body story does not end in a paragraph mark",
            &requested,
        ));
    }
    let at = paragraph.pilcrow;
    let split = paragraph.node_start < at;
    Ok(Planned {
        index,
        story: target.story.clone(),
        target: requested,
        claims: vec![Claim::Point(at)],
        touched: vec![target.para_id.clone()],
        exclusive: true,
        effect: Some(Effect::PageBreak { at, split }),
        shape: Shape::Replacement { start: at, len: 1 },
        removed: Vec::new(),
        new_paragraph_count: u32::from(split),
        suggest: false,
        control: None,
        also_changes: None,
        companion: false,
    })
}

fn plan_step<'a, T: ReadTxn>(
    views: &mut Views<'_, T>,
    source: Option<&SourceMetadata>,
    index: u32,
    step: &'a EditStep,
    numbered: &mut NumberedInserts<'a>,
) -> Result<Vec<Planned>, EditFailure> {
    let planned = match &step.operation {
        EditOperation::InsertText {
            target,
            at,
            text,
            runs,
        } => plan_text(
            views,
            source,
            index,
            step,
            target,
            Replacement::Insert(
                Content::of(text, runs, &EditTarget::from(target.clone()))?,
                *at,
            ),
        ),
        EditOperation::ReplaceText { target, text, runs } => plan_text(
            views,
            source,
            index,
            step,
            target,
            Replacement::Text(Content::of(text, runs, &EditTarget::from(target.clone()))?),
        ),
        EditOperation::DeleteText { target } => {
            plan_text(views, source, index, step, target, Replacement::Delete)
        }
        EditOperation::InsertParagraphs {
            target,
            at,
            paragraphs,
        } => plan_insert_paragraphs(
            views,
            source,
            index,
            step,
            (target, *at),
            paragraphs,
            numbered,
        ),
        EditOperation::DeleteParagraphs {
            story,
            first_para_id,
            last_para_id,
        } => plan_delete_paragraphs(
            views,
            source,
            index,
            step,
            story,
            first_para_id,
            last_para_id,
        ),
        EditOperation::SetParagraphStyle { target, style_id } => {
            plan_style(views, source, index, step, target, style_id)
        }
        EditOperation::InsertPageBreakAfter { target } => {
            plan_page_break(views, source, index, step, target)
        }
        EditOperation::InsertSectionBreakAfter { target, kind } => {
            if target.story != "body" {
                return Err(unsupported(
                    "section breaks require a body paragraph",
                    &EditTarget::Paragraph(target.clone()),
                ));
            }
            let plan = views
                .doc()
                .plan_section_break(&target.para_id, kind)
                .map_err(|message| invalid(message, &EditTarget::Paragraph(target.clone())))?;
            plan_section(views, source, index, step, plan)
        }
        EditOperation::SetSectionProperties {
            section,
            properties,
        } => {
            let target = EditTarget::Paragraph(ParagraphTarget {
                story: "body".to_owned(),
                para_id: section.clone(),
            });
            let plan = views
                .doc()
                .plan_section_properties(section, properties)
                .map_err(|message| invalid(message, &target))?;
            plan_section(views, source, index, step, plan)
        }
        EditOperation::SetContentControlText { target, text } => {
            return plan_control(views, source, index, step, target, ControlEdit::Text(text));
        }
        EditOperation::SetCheckbox { target, checked } => {
            return plan_control(
                views,
                source,
                index,
                step,
                target,
                ControlEdit::Checkbox(*checked),
            );
        }
        EditOperation::FormatText {
            target,
            set,
            clear,
            on_unsupported,
        } => plan_format(
            views,
            index,
            step,
            target,
            (set.as_ref(), clear.as_ref()),
            *on_unsupported,
        ),
    }?;
    Ok(vec![planned])
}

/// A `formatText` step: a non-empty range of one paragraph, its marks checked up front.
fn plan_format<T: ReadTxn>(
    views: &mut Views<'_, T>,
    index: u32,
    step: &EditStep,
    target: &TextTarget,
    (set, clear): (Option<&serde_json::Map<String, Value>>, Option<&Value>),
    on_unsupported: OnUnsupported,
) -> Result<Planned, EditFailure> {
    let requested = EditTarget::from(target.clone());
    let invalid_here = |message: String| invalid(message, &requested);
    let (clear, cleared) = match clear {
        Some(value) => {
            let (clear, names) = crate::format::parse_clear_marks(value).map_err(invalid_here)?;
            (Some(clear), names)
        }
        None => (None, Vec::new()),
    };
    let set = match set {
        Some(marks) if marks.is_empty() => {
            return Err(invalid_here("set must name at least one mark".to_owned()));
        }
        Some(marks) => {
            if let Some(both) = marks.keys().find(|mark| cleared.contains(mark)) {
                return Err(invalid_here(format!(
                    "mark {both:?} is both set and cleared"
                )));
            }
            crate::format::text_marks_overlay(marks).map_err(invalid_here)?
        }
        None => Vec::new(),
    };
    if set.is_empty() && clear.is_none() {
        return Err(invalid_here("formatText needs set or clear".to_owned()));
    }
    let selection = views.text(target)?;
    guard(&step.expect, &selection.text(), &requested)?;
    let story = selection.view.story.clone();
    views.check_story_writable(&story, &requested)?;
    if selection.view.structurally_revised(selection.paragraph) {
        return Err(revision_conflict(
            "the paragraph has a pending paragraph-mark revision",
            &requested,
        ));
    }
    let paragraph = selection.paragraph();
    if paragraph.run_revisions {
        return Err(revision_conflict(
            "the paragraph's runs carry tracked formatting changes",
            &requested,
        ));
    }
    let ctx = edit_ctx(&step.suggest, &requested)?;
    let (start, end) = (selection.start, selection.end);
    if start == end {
        return Err(invalid_here(
            "formatText needs a non-empty range".to_owned(),
        ));
    }
    let (raw_start, raw_end) = (paragraph.raw_at(start), paragraph.raw_after(end));
    if raw_end - raw_start != end - start {
        return Err(revision_conflict(
            "the range bridges hidden tracked content",
            &requested,
        ));
    }
    if paragraph.has_stamped_in(start, end)
        || (!ctx.is_suggesting() && paragraph.has_suggested_formatting_in(start, end))
    {
        return Err(revision_conflict(
            "the range overlaps a tracked change",
            &requested,
        ));
    }
    Ok(Planned {
        index,
        story,
        target: EditTarget::Range(selection.range()),
        claims: vec![Claim::Span(raw_start, raw_end)],
        touched: vec![paragraph.para_id.clone()],
        exclusive: false,
        effect: Some(Effect::Format {
            start: raw_start,
            end: raw_end,
            set,
            clear,
            paragraph_style: paragraph.mark.style_id(),
            source: views.doc().source_metadata(),
            para_id: paragraph.para_id.clone(),
            skip: on_unsupported == OnUnsupported::Skip,
            ctx,
        }),
        shape: Shape::Raw {
            start: raw_start,
            len: raw_end - raw_start,
        },
        removed: Vec::new(),
        new_paragraph_count: 0,
        suggest: step.suggest.is_some(),
        control: None,
        also_changes: None,
        companion: false,
    })
}

/// One executed step: the story-length change and what the operation minted.
#[derive(Default)]
struct Executed {
    delta: i64,
    new_ids: Vec<String>,
    revision_ids: Vec<String>,
    skipped: Vec<SkippedParagraph>,
    /// A policy refusal found while executing; the whole batch refuses with it.
    refused: Option<EditFailure>,
    /// Units between a replacement's start and the text it inserted.
    inserted_offset: u32,
}

fn staging_error(index: u32, error: impl fmt::Display) -> EditError {
    EditError::InvalidUpdate(format!("staged step {index} failed: {error}"))
}

fn execute(stage: &EditingDoc, steps: &[Planned]) -> EditResult<Vec<Option<Executed>>> {
    let mut executed: Vec<Option<Executed>> = steps.iter().map(|_| None).collect();
    for (slot, planned) in steps.iter().enumerate() {
        match &planned.effect {
            Some(Effect::Style(plan)) => {
                stage
                    .apply_style_plan(&planned.story, plan)
                    .map_err(|error| staging_error(planned.index, error))?;
                executed[slot] = Some(Executed::default());
            }
            Some(Effect::Section(plan)) => {
                let new_ids = stage
                    .apply_section_plan(plan)
                    .map_err(|error| staging_error(planned.index, error))?;
                executed[slot] = Some(Executed {
                    delta: new_ids.len() as i64,
                    new_ids,
                    ..Executed::default()
                });
            }
            Some(Effect::Control(fill)) => {
                let new_ids = stage
                    .apply_control_fill(&planned.story, fill)
                    .map_err(|error| staging_error(planned.index, error))?;
                executed[slot] = Some(Executed {
                    new_ids,
                    ..Executed::default()
                });
            }
            Some(Effect::Format {
                start,
                end,
                set,
                clear,
                paragraph_style,
                source,
                para_id,
                skip,
                ctx,
            }) => {
                let outcome = match stage.format_for_batch(
                    ctx,
                    StoryRange::new(planned.story.as_str(), *start, *end),
                    set,
                    clear.as_ref(),
                    paragraph_style.as_deref(),
                    source.as_deref(),
                ) {
                    Ok((revision_ids, kept)) if kept.is_empty() => Executed {
                        revision_ids,
                        ..Executed::default()
                    },
                    Ok((_, kept)) => {
                        let reasons: Vec<&str> = kept.keys().map(|reason| reason.as_str()).collect();
                        if *skip {
                            Executed {
                                skipped: reasons
                                    .iter()
                                    .map(|reason| SkippedParagraph {
                                        para_id: para_id.clone(),
                                        reason: (*reason).to_owned(),
                                    })
                                    .collect(),
                                ..Executed::default()
                            }
                        } else {
                            Executed {
                                refused: Some(
                                    unsupported(
                                        format!(
                                            "saving paragraph {para_id} rewritten would lose content ({}); pass onUnsupported: \"skip\" to leave it as it is",
                                            reasons.join(", ")
                                        ),
                                        &planned.target,
                                    )
                                    .at(planned.index),
                                ),
                                ..Executed::default()
                            }
                        }
                    }
                    Err(crate::OpError::SuggestedFormattingOverContainer) => Executed {
                        refused: Some(
                            unsupported(
                                "suggested formatting cannot cross a field, a content control or a field result",
                                &planned.target,
                            )
                            .at(planned.index),
                        ),
                        ..Executed::default()
                    },
                    Err(error) => return Err(staging_error(planned.index, error)),
                };
                executed[slot] = Some(outcome);
            }
            _ => {}
        }
    }
    let order = execution_order(steps);
    for slot in order {
        let planned = &steps[slot];
        let story = planned.story.as_str();
        let before = stage.story_len(story)?;
        let mut outcome = Executed::default();
        let fail = |error: crate::OpError| staging_error(planned.index, error);
        match planned.effect.as_ref() {
            Some(Effect::Insert { at, runs, ctx }) => {
                let runs: Vec<_> = runs.iter().map(OverlayRun::slice).collect();
                let receipt = stage
                    .insert_runs(ctx, Position::new(story, *at), &runs, FormatPolicy::Inherit)
                    .map_err(fail)?;
                outcome.revision_ids = receipt.revision_ids;
            }
            Some(Effect::Replace {
                start,
                end,
                runs,
                ctx,
            }) => {
                let range = StoryRange::new(story, *start, *end);
                let (receipt, at) = match runs.as_slice() {
                    // Keeps the paragraph index, so a place does not cost a read of the story.
                    [run] if run.overlay.is_empty() => {
                        stage.replace_range_placed(ctx, range, &run.text)
                    }
                    runs => {
                        let runs: Vec<_> = runs.iter().map(OverlayRun::slice).collect();
                        stage.replace_runs_placed(ctx, range, &runs)
                    }
                }
                .map_err(fail)?;
                outcome.revision_ids = receipt.revision_ids;
                outcome.inserted_offset = at - start;
            }
            Some(Effect::Delete { start, end, ctx }) => {
                let receipt = stage
                    .delete_range(ctx, StoryRange::new(story, *start, *end))
                    .map_err(fail)?;
                outcome.revision_ids = receipt.revision_ids;
            }
            Some(Effect::Rich {
                start,
                end,
                runs,
                ctx,
            }) => {
                let (receipt, at) = stage
                    .replace_range_rich_placed(ctx, StoryRange::new(story, *start, *end), runs)
                    .map_err(fail)?;
                outcome.revision_ids = receipt.revision_ids;
                outcome.inserted_offset = at - start;
            }
            Some(Effect::Paragraphs { at, records }) => {
                outcome.new_ids = stage
                    .insert_paragraph_records(story, *at, records)
                    .map_err(fail)?;
            }
            Some(Effect::PageBreak { at, split }) => {
                let ctx = EditCtx::local("", "");
                let result = (|| {
                    if *split {
                        let split = stage.split_paragraph_in_transaction(
                            &ctx,
                            &mut stage.transact_for(&ctx),
                            Position::new(story, *at),
                            None,
                            None,
                        )?;
                        outcome.new_ids.push(split.into_new_id());
                        outcome.inserted_offset = 1;
                    }
                    stage.insert_embed(
                        &ctx,
                        Position::new(story, *at + outcome.inserted_offset),
                        "pageBreak",
                        Vec::new(),
                    )
                })();
                match result {
                    Ok(receipt) => outcome.new_ids.extend(receipt.new_para_ids),
                    Err(error) => {
                        outcome.refused =
                            Some(unsupported(error.to_string(), &planned.target).at(planned.index));
                        executed[slot] = Some(outcome);
                        break;
                    }
                }
            }
            Some(Effect::RemoveParagraphs { start, end }) => {
                stage
                    .remove_paragraph_records(story, *start, *end)
                    .map_err(fail)?;
            }
            Some(
                Effect::Style(_) | Effect::Control(_) | Effect::Section(_) | Effect::Format { .. },
            )
            | None => continue,
        }
        outcome.delta = i64::from(stage.story_len(story)?) - i64::from(before);
        executed[slot] = Some(outcome);
    }
    Ok(executed)
}

fn execution_order(steps: &[Planned]) -> Vec<usize> {
    let mut order: Vec<usize> = (0..steps.len())
        .filter(|slot| {
            steps[*slot]
                .effect
                .as_ref()
                .is_some_and(|effect| effect.shifting_start().is_some())
        })
        .collect();
    order.sort_by_key(|slot| {
        std::cmp::Reverse(
            steps[*slot]
                .effect
                .as_ref()
                .and_then(Effect::shifting_start),
        )
    });
    order
}

fn changed_stories(steps: &[Planned], executed: &[Option<Executed>]) -> Vec<String> {
    steps
        .iter()
        .zip(executed)
        .filter(|(_, outcome)| {
            outcome
                .as_ref()
                .is_some_and(|outcome| outcome.skipped.is_empty())
        })
        .flat_map(|(planned, _)| {
            std::iter::once(planned.story.clone()).chain(planned.also_changes.clone())
        })
        .collect::<BTreeSet<_>>()
        .into_iter()
        .collect()
}

fn execute_direct(
    doc: &EditingDoc,
    txn: &mut TransactionMut<'_>,
    steps: &[Planned],
) -> EditResult<Vec<Option<Executed>>> {
    let mut executed: Vec<Option<Executed>> = steps.iter().map(|_| None).collect();
    for slot in execution_order(steps) {
        let planned = &steps[slot];
        let story = planned.story.as_str();
        let text_ref =
            story_ref(txn, story).map_err(|error| staging_error(planned.index, error))?;
        let before = text_ref.len(txn);
        let mut outcome = Executed::default();
        let fail = |error: crate::OpError| staging_error(planned.index, error);
        match planned.effect.as_ref() {
            Some(Effect::Insert { at, runs, ctx }) => {
                let runs: Vec<_> = runs.iter().map(OverlayRun::slice).collect();
                let receipt = doc
                    .insert_runs_observed_in(
                        txn,
                        ctx,
                        Position::new(story, *at),
                        &runs,
                        FormatPolicy::Inherit,
                        None,
                        |_| {},
                    )
                    .map_err(fail)?;
                outcome.revision_ids = receipt.revision_ids;
            }
            Some(Effect::Replace {
                start,
                end,
                runs,
                ctx,
            }) => {
                let runs: Vec<_> = runs.iter().map(OverlayRun::slice).collect();
                let (receipt, at) = doc
                    .replace_runs_placed_in(txn, ctx, StoryRange::new(story, *start, *end), &runs)
                    .map_err(fail)?;
                outcome.revision_ids = receipt.revision_ids;
                outcome.inserted_offset = at - start;
            }
            Some(Effect::Delete { start, end, ctx }) => {
                let receipt = doc
                    .delete_range_in(txn, ctx, StoryRange::new(story, *start, *end))
                    .map_err(fail)?;
                outcome.revision_ids = receipt.revision_ids;
            }
            _ => return Err(staging_error(planned.index, "effect was not admitted")),
        }
        outcome.delta = i64::from(text_ref.len(txn)) - i64::from(before);
        executed[slot] = Some(outcome);
    }
    Ok(executed)
}

fn shifted(steps: &[Planned], executed: &[Option<Executed>], story: &str, raw: u32) -> u32 {
    let delta: i64 = steps
        .iter()
        .zip(executed)
        .filter(|(planned, _)| planned.story == story)
        .filter_map(|(planned, outcome)| {
            let start = planned.effect.as_ref()?.shifting_start()?;
            (start < raw).then(|| outcome.as_ref().map_or(0, |outcome| outcome.delta))
        })
        .sum();
    (i64::from(raw) + delta).max(0) as u32
}

fn receipts<T: ReadTxn>(
    views: &mut Views<'_, T>,
    steps: &[Planned],
    executed: &[Option<Executed>],
) -> Vec<EditReceipt> {
    let companion_changes: BTreeSet<u32> = steps
        .iter()
        .zip(executed)
        .filter(|(planned, outcome)| planned.companion && outcome.is_some())
        .map(|(planned, _)| planned.index)
        .collect();
    steps
        .iter()
        .zip(executed)
        .filter(|(planned, _)| !planned.companion)
        .map(|(planned, outcome)| {
            let story = views.story(&planned.story, EditTextView::Accepted);
            let paragraph_range = |story: &StoryView, para_id: &str| {
                let paragraph = story
                    .paragraphs
                    .iter()
                    .find(|paragraph| paragraph.para_id == para_id)?;
                Some((paragraph.para_id.clone(), paragraph.len()))
            };
            let range = story.as_deref().and_then(|story| match &planned.shape {
                Shape::Raw { start, len } => {
                    let start = shifted(steps, executed, &planned.story, *start);
                    story.range_of_raw(start, start + len)
                }
                Shape::Replacement { start, len } => {
                    let offset = outcome
                        .as_ref()
                        .map_or(0, |outcome| outcome.inserted_offset);
                    let start = shifted(steps, executed, &planned.story, *start) + offset;
                    story.range_of_raw(start, start + len)
                }
                Shape::Paragraph(para_id) => {
                    let (para_id, len) = paragraph_range(story, para_id)?;
                    Some(text_range(&planned.story, &para_id, 0, &para_id, len))
                }
                Shape::NewParagraphs => {
                    let ids = &outcome.as_ref()?.new_ids;
                    let (first, _) = paragraph_range(story, ids.first()?)?;
                    let (last, len) = paragraph_range(story, ids.last()?)?;
                    Some(text_range(&planned.story, &first, 0, &last, len))
                }
                Shape::Story => {
                    let first = story.paragraphs.first()?;
                    let last = story.paragraphs.last()?;
                    Some(text_range(
                        &planned.story,
                        &first.para_id,
                        0,
                        &last.para_id,
                        last.len(),
                    ))
                }
            });
            let paragraphs = |ids: &[String]| {
                ids.iter()
                    .map(|para_id| ParagraphTarget {
                        story: planned.story.clone(),
                        para_id: para_id.clone(),
                    })
                    .collect()
            };
            EditReceipt {
                step_index: planned.index,
                changed: outcome
                    .as_ref()
                    .is_some_and(|outcome| outcome.skipped.is_empty())
                    || companion_changes.contains(&planned.index),
                range,
                new_paragraphs: outcome
                    .as_ref()
                    .map_or_else(Vec::new, |outcome| paragraphs(&outcome.new_ids)),
                removed_paragraphs: if outcome.is_some() {
                    paragraphs(&planned.removed)
                } else {
                    Vec::new()
                },
                revision_ids: outcome
                    .as_ref()
                    .map_or_else(Vec::new, |outcome| outcome.revision_ids.clone()),
                control: planned.control.clone(),
                skipped: outcome
                    .as_ref()
                    .map_or_else(Vec::new, |outcome| outcome.skipped.clone()),
            }
        })
        .collect()
}

fn text_range(story: &str, first: &str, start: u32, last: &str, end: u32) -> TextRange {
    TextRange {
        story: story.to_owned(),
        start: crate::TextPosition {
            para_id: first.to_owned(),
            offset: start,
        },
        end: crate::TextPosition {
            para_id: last.to_owned(),
            offset: end,
        },
        view: EditTextView::Accepted,
    }
}

impl EditingDoc {
    fn plan(
        &self,
        request: &EditRequest,
        capture: bool,
    ) -> Result<(Plan, Option<Base>), EditRefusal> {
        let steps: Vec<BatchStep<'_>> = request.steps.iter().map(BatchStep::Edit).collect();
        self.plan_steps(
            &request.expect_version,
            request.source,
            &steps,
            if capture {
                Capture::Replica
            } else {
                Capture::None
            },
            MAX_STAGING_BYTES,
        )
    }

    fn plan_steps(
        &self,
        expect_version: &DocumentVersion,
        edit_source: EditSource,
        steps: &[BatchStep<'_>],
        capture: Capture,
        staging_limit: usize,
    ) -> Result<(Plan, Option<Base>), EditRefusal> {
        let nonce = self.version_nonce.load(Ordering::Relaxed);
        let epoch = self.epoch.load(Ordering::Relaxed);
        let version = version_token(nonce, epoch);
        check_budget(steps).map_err(|failure| refusal(version.clone(), failure))?;
        if *expect_version != version {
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
        if holds_pending(&txn) {
            return Err(unintegrated(version));
        }
        let source = self.source_metadata();
        let mut views = Views::committed(self, &txn);
        let mut planned_steps = Vec::with_capacity(steps.len());
        let mut numbered = NumberedInserts {
            enabled: edit_source != EditSource::Agent
                && txn
                    .get_map(crate::style_languages::STYLE_LANGUAGES)
                    .is_none_or(|map| map.len(&txn) == 0),
            ..NumberedInserts::default()
        };
        for (index, step) in steps.iter().enumerate() {
            let index = index as u32;
            if let Some(story) = step.story()
                && crate::empty_cells::is_empty_cell(&txn, story)
            {
                let failure = numbered
                    .first_refusal
                    .unwrap_or_else(|| cell_has_no_story(story, None).at(index));
                return Err(refusal(version, failure));
            }
            let planned = match step {
                BatchStep::Edit(step) => {
                    plan_step(&mut views, source.as_deref(), index, step, &mut numbered)
                }
                BatchStep::Rich(rich) => plan_rich(&mut views, source.as_deref(), index, rich)
                    .map(|planned| vec![planned]),
            }
            .map_err(|failure| {
                refusal(
                    version.clone(),
                    numbered
                        .first_refusal
                        .clone()
                        .unwrap_or_else(|| failure.at(index)),
                )
            })?;
            for planned in planned {
                if let Some(earlier) = planned_steps
                    .iter()
                    .find(|earlier: &&Planned| earlier.conflicts(&planned))
                {
                    let mut conflict = failure(
                        EditFailureCode::OverlappingSteps,
                        format!("step {index} conflicts with step {}", earlier.index),
                        Some(planned.target.clone()),
                    )
                    .at(index);
                    conflict.conflicting_step_index = Some(earlier.index);
                    return Err(refusal(version, numbered.first_refusal.unwrap_or(conflict)));
                }
                planned_steps.push(planned);
            }
        }
        let inserted: usize = planned_steps
            .iter()
            .map(|planned| planned.new_paragraph_count as usize)
            .sum();
        if inserted > MAX_INSERTED_PARAGRAPHS {
            return Err(refusal(
                version,
                numbered.first_refusal.unwrap_or_else(paragraph_limit),
            ));
        }
        if let Some(first) = &numbered.first_refusal {
            let limits = docx_parse::ParseLimits::default();
            let mut budget = docx_parse::ParseBudget::new(&limits);
            let mut ids = docx_parse::HexIdAllocator::from_sha256(&"0".repeat(64))
                .expect("64 hexadecimal digits");
            let source = source
                .as_deref()
                .expect("numbered inserts have source metadata");
            for (step, position, style, text) in numbered.paragraphs {
                let planned = planned_steps
                    .iter_mut()
                    .find(|planned| planned.index == step)
                    .expect("numbered inserts have a planned step");
                let record = source.numbered_paragraph(
                    &numbered.styles[style],
                    style,
                    &text,
                    &mut budget,
                    &mut ids,
                );
                let record = match record {
                    Ok(Some(record)) => record,
                    Err(error @ docx_parse::ParseError::ResourceLimit { .. }) => {
                        return Err(refusal(
                            version,
                            failure(
                                EditFailureCode::LimitExceeded,
                                error.to_string(),
                                Some(planned.target.clone()),
                            )
                            .at(step),
                        ));
                    }
                    _ => return Err(refusal(version, first.clone())),
                };
                let Some(Effect::Paragraphs { records, .. }) = planned.effect.as_mut() else {
                    unreachable!("numbered inserts are planned paragraph effects");
                };
                records[position] = record;
            }
        }
        let steps = planned_steps;
        let mut direct = false;
        let base = if !matches!(capture, Capture::None)
            && steps.iter().any(|planned| planned.effect.is_some())
        {
            let direct_len =
                if matches!(capture, Capture::Direct) && direct_admissible(self, &txn, &steps) {
                    deterministic::fork_state_len_v1(&txn, self.keeps_deleted())
                } else {
                    None
                };
            if direct_len.is_some_and(|len| len <= staging_limit) {
                direct = true;
                None
            } else {
                let base = Base::capture(&txn, staging_limit).map_err(|failure| {
                    refusal(
                        version.clone(),
                        numbered.first_refusal.clone().unwrap_or(failure),
                    )
                })?;
                Some(base)
            }
        } else {
            None
        };
        Ok((
            Plan {
                base_version: version,
                nonce,
                epoch,
                source: edit_source,
                steps,
                direct,
                first_numbered_refusal: numbered.first_refusal,
            },
            base,
        ))
    }

    /// Resolves, stages and rehearses a batch like [`EditingDoc::apply_edits`], then discards it:
    /// nothing changes and no ids are reserved. `Err` means an internal failure.
    pub fn validate_edits(
        &self,
        request: &EditRequest,
    ) -> EditResult<Result<EditValidation, EditRefusal>> {
        let (plan, base) = match self.plan(request, true) {
            Ok(planned) => planned,
            Err(refusal) => return Ok(Err(refusal)),
        };
        let executed = match base {
            Some(base) => match self.stage(&plan, base)? {
                Ok(staged) => staged.executed,
                Err(refusal) => return Ok(Err(refusal)),
            },
            None => Vec::new(),
        };
        Ok(Ok(EditValidation {
            base_version: plan.base_version,
            would_apply: plan.steps.iter().any(|planned| planned.effect.is_some()),
            previews: plan
                .steps
                .iter()
                .enumerate()
                .filter(|(_, planned)| !planned.companion)
                .map(|(slot, planned)| EditPreview {
                    step_index: planned.index,
                    target: planned.target.clone(),
                    would_change: planned.effect.is_some()
                        || plan.steps.iter().any(|other| {
                            other.companion
                                && other.index == planned.index
                                && other.effect.is_some()
                        }),
                    new_paragraph_count: executed
                        .get(slot)
                        .and_then(Option::as_ref)
                        .map_or(planned.new_paragraph_count, |outcome| {
                            outcome.new_ids.len() as u32
                        }),
                    would_create_revisions: planned.suggest && planned.effect.is_some(),
                    control: planned.control.clone(),
                })
                .collect(),
        }))
    }

    /// Applies every step or none. Policy failures come back as an [`EditRefusal`] with the
    /// document, history and id allocation untouched; `Err` means an internal failure.
    ///
    /// `history` must be this document's undo session. An applied batch is one committed
    /// transaction: one undo step for [`EditHistory::Separate`], none for [`EditHistory::None`].
    pub fn apply_edits(
        &self,
        request: &EditRequest,
        history: &UndoSession,
    ) -> EditResult<Result<EditApplication, EditRefusal>> {
        let steps: Vec<BatchStep<'_>> = request.steps.iter().map(BatchStep::Edit).collect();
        self.apply_steps(
            &request.expect_version,
            request.source,
            request.history,
            &steps,
            history,
            MAX_STAGING_BYTES,
        )
    }

    /// [`EditingDoc::apply_edits`] over batch steps, staging at most `staging_limit` bytes.
    pub(crate) fn apply_steps(
        &self,
        expect_version: &DocumentVersion,
        edit_source: EditSource,
        history_mode: EditHistory,
        steps: &[BatchStep<'_>],
        history: &UndoSession,
        staging_limit: usize,
    ) -> EditResult<Result<EditApplication, EditRefusal>> {
        let _host_edit = HostEditGuard::new(&self.host_edit_depth);
        if !history.belongs_to(self) {
            return Err(EditError::InvalidUpdate(
                "the undo history belongs to another document".to_owned(),
            ));
        }
        let capture =
            if self.direct_batches.load(Ordering::Relaxed) && history_mode == EditHistory::None {
                Capture::Direct
            } else {
                Capture::Replica
            };
        let (plan, base) =
            match self.plan_steps(expect_version, edit_source, steps, capture, staging_limit) {
                Ok(planned) => planned,
                Err(refusal) => return Ok(Err(refusal)),
            };
        if plan.direct {
            return self.apply_direct(plan, history);
        }
        let Some(base) = base else {
            let txn = self.yrs_doc().transact();
            let mut views = Views::committed(self, &txn);
            let executed: Vec<Option<Executed>> = plan.steps.iter().map(|_| None).collect();
            return Ok(Ok(EditApplication {
                version: plan.base_version.clone(),
                base_version: plan.base_version,
                applied: false,
                source: plan.source,
                changed_stories: Vec::new(),
                receipts: receipts(&mut views, &plan.steps, &executed),
            }));
        };
        let staged = match self.stage(&plan, base)? {
            Ok(staged) => staged,
            Err(refusal) => return Ok(Err(refusal)),
        };
        let receipts = {
            let txn = staged.stage.yrs_doc().transact();
            let mut views = Views::new(&staged.stage, &txn);
            receipts(&mut views, &plan.steps, &staged.executed)
        };
        let source = plan.source;
        let base_version = plan.base_version.clone();
        Ok(self
            .adopt_staged(plan, staged, history_mode, history)?
            .map(|changed_stories| EditApplication {
                base_version,
                version: self.version(),
                applied: true,
                source,
                changed_stories,
                receipts,
            }))
    }

    /// Commits a staged plan as one transaction; returns the stories it changed.
    fn adopt_staged(
        &self,
        plan: Plan,
        staged: Staged,
        history_mode: EditHistory,
        history: &UndoSession,
    ) -> EditResult<Result<Vec<String>, EditRefusal>> {
        let adoption = Update::decode_v1(&staged.update)
            .map_err(|error| EditError::InvalidUpdate(error.to_string()))?;
        if let Err(refusal) = self.check_commit(&plan) {
            return Ok(Err(refusal));
        }
        match history_mode {
            EditHistory::Separate => history.track(self),
            EditHistory::None => {}
        }
        history.add_undo_barrier();
        let valued = {
            let _watch = (!staged.tracks_text_provenance)
                .then(|| self.watch_provenance(crate::provenance::WatchKind::All))
                .flatten();
            let mut txn = match history_mode {
                EditHistory::Separate => self.yrs_doc().transact_mut_with(self.client_id),
                EditHistory::None => self.yrs_doc().transact_mut_with(HOST_ORIGIN),
            };
            if self.epoch.load(Ordering::Relaxed) != plan.epoch
                || self.version_nonce.load(Ordering::Relaxed) != plan.nonce
            {
                drop(txn);
                return Ok(Err(stale(self.version())));
            }
            let valued = valued_embeds(&txn, &plan.steps)?;
            txn.apply_update(adoption)
                .map_err(|error| EditError::InvalidUpdate(error.to_string()))?;
            if staged.tracks_text_provenance {
                self.adopt_staged_provenance(&staged.stage);
            }
            self.adopt_deleted(&staged.stage);
            valued
        };
        history.add_undo_barrier();
        self.drop_values(&valued);
        self.ids.adopt(&staged.stage.ids);
        Ok(Ok(staged.changed_stories))
    }

    /// Replaces every place of `request` as typing over it does, inserted text included, in one
    /// transaction and one undo step, or none of them. Places where nobody can type, around objects
    /// and beside pending changes that are not shown stay.
    pub(crate) fn replace_places(
        &self,
        request: &PlacesRequest,
        history: &UndoSession,
    ) -> EditResult<Result<PlacesReplaced, EditRefusal>> {
        let _host_edit = HostEditGuard::new(&self.host_edit_depth);
        if !history.belongs_to(self) {
            return Err(EditError::InvalidUpdate(
                "the undo history belongs to another document".to_owned(),
            ));
        }
        let (plan, base, kept) = match self.plan_places(request) {
            Ok(planned) => planned,
            Err(refusal) => return Ok(Err(refusal)),
        };
        let replaced = request.targets.len() - kept;
        let Some(base) = base else {
            return Ok(Ok(PlacesReplaced {
                version: plan.base_version,
                applied: false,
                replaced,
                kept,
                changed_stories: Vec::new(),
            }));
        };
        let staged = match self.stage(&plan, base)? {
            Ok(staged) => staged,
            Err(refusal) => return Ok(Err(refusal)),
        };
        Ok(self
            .adopt_staged(plan, staged, EditHistory::Separate, history)?
            .map(|changed_stories| PlacesReplaced {
                version: self.version(),
                applied: true,
                replaced,
                kept,
                changed_stories,
            }))
    }

    /// Resolves every place before any is written; returns how many stay as they are.
    fn plan_places(
        &self,
        request: &PlacesRequest,
    ) -> Result<(Plan, Option<Base>, usize), EditRefusal> {
        let nonce = self.version_nonce.load(Ordering::Relaxed);
        let epoch = self.epoch.load(Ordering::Relaxed);
        let version = version_token(nonce, epoch);
        let refuse = |failure| refusal(version.clone(), failure);
        let text = edit_text(&request.text);
        let inserted = request.targets.len().saturating_mul(text.len());
        if request.targets.len() > MAX_PLACES || inserted > MAX_STAGING_BYTES {
            return Err(refuse(failure(
                EditFailureCode::LimitExceeded,
                format!(
                    "a replacement takes at most {MAX_PLACES} places and {MAX_STAGING_BYTES} bytes"
                ),
                None,
            )));
        }
        if request.expect_version != version {
            return Err(stale(version.clone()));
        }
        let txn = self.yrs_doc().transact();
        if holds_pending(&txn) {
            return Err(unintegrated(version.clone()));
        }
        let mut views = Views::committed(self, &txn);
        // as for a letter that is typed there: the nearest control decides
        let ownership = views.ownership();
        let mut open: HashMap<&str, bool> = HashMap::new();
        for place in &request.targets {
            open.entry(&place.story).or_insert_with(|| {
                !crate::empty_cells::is_empty_cell(&txn, &place.story)
                    && ownership.locks(&place.story) == Some(false)
            });
        }
        let mut steps = Vec::with_capacity(request.targets.len());
        let mut kept = 0;
        for (index, place) in request.targets.iter().enumerate() {
            let index = index as u32;
            let target = EditTarget::Range(place.clone());
            let at = |failure: EditFailure| refuse(failure.at(index));
            validate_text(&text).map_err(|_| {
                at(invalid(
                    "replacement text may not contain paragraph or line breaks",
                    &target,
                ))
            })?;
            let ctx = edit_ctx(&request.suggest, &target).map_err(at)?;
            let selection = match views.text(&TextTarget::Range(place.clone())) {
                Ok(selection) => selection,
                // Lines a pending change joins are found as one, so a place may lie past the end of its own.
                Err(_) if lies_in_joined_line(&mut views, place) => {
                    kept += 1;
                    continue;
                }
                Err(failure) => return Err(at(failure)),
            };
            let paragraph = selection.paragraph();
            let (start, end) = (
                paragraph.raw_at(selection.start),
                paragraph.raw_after(selection.end),
            );
            if !open[place.story.as_str()]
                || start >= end
                || paragraph.has_atom_in(selection.start, selection.end)
                || PendingChanges::at(&selection).keep_from_replacing(request.suggest.is_some())
            {
                kept += 1;
                continue;
            }
            if selection.text() == text {
                continue;
            }
            steps.push(Planned {
                index,
                story: place.story.clone(),
                target,
                claims: Vec::new(),
                touched: Vec::new(),
                exclusive: false,
                effect: Some(Effect::Replace {
                    start,
                    end,
                    runs: vec![OverlayRun::plain(&text)],
                    ctx,
                }),
                shape: Shape::Story,
                removed: Vec::new(),
                new_paragraph_count: 0,
                suggest: request.suggest.is_some(),
                control: None,
                also_changes: None,
                companion: false,
            });
        }
        let span = |step: &Planned| match &step.effect {
            Some(Effect::Replace { start, end, .. }) => (*start, *end),
            _ => unreachable!("every place is a replacement"),
        };
        steps.sort_by(|a, b| a.story.cmp(&b.story).then_with(|| span(a).cmp(&span(b))));
        if let Some(pair) = steps
            .windows(2)
            .find(|pair| pair[0].story == pair[1].story && span(&pair[0]).1 > span(&pair[1]).0)
        {
            return Err(refuse(
                failure(
                    EditFailureCode::OverlappingSteps,
                    "two of the places overlap".to_owned(),
                    Some(pair[1].target.clone()),
                )
                .at(pair[1].index),
            ));
        }
        let base = if steps.is_empty() {
            None
        } else {
            Some(Base::capture(&txn, MAX_STAGING_BYTES).map_err(refuse)?)
        };
        let plan = Plan {
            base_version: version.clone(),
            nonce,
            epoch,
            source: EditSource::Host,
            steps,
            direct: false,
            first_numbered_refusal: None,
        };
        Ok((plan, base, kept))
    }

    fn apply_direct(
        &self,
        plan: Plan,
        history: &UndoSession,
    ) -> EditResult<Result<EditApplication, EditRefusal>> {
        if let Err(refusal) = self.check_commit(&plan) {
            return Ok(Err(refusal));
        }
        history.add_undo_barrier();
        let (changed_stories, receipts) = {
            let _watch = (plan.source != EditSource::Agent)
                .then(|| self.watch_provenance(crate::provenance::WatchKind::All))
                .flatten();
            let mut txn = self.yrs_doc().transact_mut_with(HOST_ORIGIN);
            if self.epoch.load(Ordering::Relaxed) != plan.epoch
                || self.version_nonce.load(Ordering::Relaxed) != plan.nonce
            {
                drop(txn);
                return Ok(Err(stale(self.version())));
            }
            // Match adoption's non-local formatting cleanup.
            txn.apply_update(Update::new())
                .map_err(|error| EditError::InvalidUpdate(error.to_string()))?;
            let executed = execute_direct(self, &mut txn, &plan.steps)?;
            let changed_stories = changed_stories(&plan.steps, &executed);
            let mut views = Views::uncommitted(self, &txn);
            let receipts = receipts(&mut views, &plan.steps, &executed);
            (changed_stories, receipts)
        };
        history.add_undo_barrier();
        self.direct_batches_applied.fetch_add(1, Ordering::Relaxed);
        Ok(Ok(EditApplication {
            base_version: plan.base_version,
            version: self.version(),
            applied: true,
            source: plan.source,
            changed_stories,
            receipts,
        }))
    }

    /// Executes a plan on a private [`EditingDoc::fork`], validates the staged stories, and
    /// rehearses the resulting update against the base.
    fn stage(&self, plan: &Plan, base: Base) -> EditResult<Result<Staged, EditRefusal>> {
        let stage = self.fork(&base.update)?;
        let tracks_text_provenance = plan.source == EditSource::Agent
            && plan.steps.iter().all(|step| {
                matches!(
                    step.effect,
                    None | Some(
                        Effect::Insert { .. } | Effect::Replace { .. } | Effect::Delete { .. }
                    )
                )
            })
            && self.stage_text_provenance(&stage);
        let executed = execute(&stage, &plan.steps)?;
        if let Some(failure) = executed
            .iter()
            .flatten()
            .find_map(|outcome| outcome.refused.clone())
        {
            let failure = plan.first_numbered_refusal.clone().unwrap_or(failure);
            return Ok(Err(refusal(plan.base_version.clone(), failure)));
        }
        let changed_stories = changed_stories(&plan.steps, &executed);
        if let Err(failure) = validate_stage(self, &stage, &executed, &changed_stories) {
            let failure = plan.first_numbered_refusal.clone().unwrap_or(failure);
            return Ok(Err(refusal(plan.base_version.clone(), failure)));
        }
        let update = deterministic::encode_diff_v1(&stage.yrs_doc().transact(), &base.state_vector);
        rehearse(
            self.client_id,
            &base.update,
            &update,
            &stage,
            &changed_stories,
        )?;
        Ok(Ok(Staged {
            stage,
            executed,
            changed_stories,
            update,
            tracks_text_provenance,
        }))
    }

    /// Resolves tracked changes by revision id in one transaction outside undo history, as a host
    /// batch commits: the `accept` ids apply and the `reject` ids roll back, as
    /// [`EditingDoc::accept_change`] and [`EditingDoc::reject_change`] resolve them. An id that
    /// matches nothing is skipped; any other failure leaves the document unchanged. Returns the
    /// ids resolved, or an `unsupported` refusal while the document holds updates that are not
    /// integrated yet.
    pub fn settle_revisions(
        &self,
        accept: &[crate::RevisionId],
        reject: &[crate::RevisionId],
        history: &UndoSession,
    ) -> crate::OpResult<Result<Vec<crate::RevisionId>, EditRefusal>> {
        if !history.belongs_to(self) {
            return Err(EditError::InvalidUpdate(
                "the undo history belongs to another document".to_owned(),
            )
            .into());
        }
        let (nonce, epoch) = (
            self.version_nonce.load(Ordering::Relaxed),
            self.epoch.load(Ordering::Relaxed),
        );
        let (state, state_vector) = {
            let txn = self.yrs_doc().transact();
            if holds_pending(&txn) {
                return Ok(Err(unintegrated(self.version())));
            }
            (
                deterministic::encode_state_as_update_v1(&txn, &StateVector::default()),
                txn.state_vector(),
            )
        };
        let stage = self.fork(&state)?;
        let ctx = EditCtx::system("");
        let mut resolved = Vec::new();
        for (ids, accepting) in [(accept, true), (reject, false)] {
            for id in ids {
                let target = crate::ChangeTarget::Revision(id.clone());
                let outcome = if accepting {
                    stage.accept_change(&ctx, &target)
                } else {
                    stage.reject_change(&ctx, &target)
                };
                match outcome {
                    Ok(receipt) => resolved.extend(receipt.revision_ids),
                    Err(crate::OpError::UnknownChange(_)) => {}
                    Err(error) => return Err(error),
                }
            }
        }
        if resolved.is_empty() {
            return Ok(Ok(resolved));
        }
        let update = deterministic::encode_diff_v1(&stage.yrs_doc().transact(), &state_vector);
        let adoption = Update::decode_v1(&update)
            .map_err(|error| EditError::InvalidUpdate(error.to_string()))?;
        history.add_undo_barrier();
        {
            let _watch = self.watch_provenance(crate::provenance::WatchKind::All);
            let mut txn = self.yrs_doc().transact_mut_with(HOST_ORIGIN);
            if self.version_nonce.load(Ordering::Relaxed) != nonce
                || self.epoch.load(Ordering::Relaxed) != epoch
            {
                return Err(EditError::InvalidUpdate(
                    "the document changed while its revisions were settling".to_owned(),
                )
                .into());
            }
            if holds_pending(&txn) {
                return Ok(Err(unintegrated(self.version())));
            }
            txn.apply_update(adoption)
                .map_err(|error| EditError::InvalidUpdate(error.to_string()))?;
        }
        history.add_undo_barrier();
        self.ids.adopt(&stage.ids);
        Ok(Ok(resolved))
    }

    /// Drops the authored values of the text controls a committed batch filled, in a transaction
    /// of its own so undoing the fill never brings them back.
    fn drop_values(&self, valued: &[yrs::MapRef]) {
        if valued.is_empty() {
            return;
        }
        let mut txn = self.yrs_doc().transact_mut_with(HOST_ORIGIN);
        for map in valued {
            if !AsRef::<yrs::branch::Branch>::as_ref(map).is_deleted() {
                yrs::Map::remove(map, &mut txn, "value");
            }
        }
    }

    fn check_commit(&self, plan: &Plan) -> Result<(), EditRefusal> {
        let txn = self.yrs_doc().transact();
        let current = self.version();
        if self.version_nonce.load(Ordering::Relaxed) != plan.nonce
            || self.epoch.load(Ordering::Relaxed) != plan.epoch
        {
            return Err(stale(current));
        }
        if holds_pending(&txn) {
            return Err(unintegrated(current));
        }
        Ok(())
    }
}

/// The embeds of the text controls `steps` fill that carry an authored value, read from the state
/// they were planned on.
fn valued_embeds<T: ReadTxn>(txn: &T, steps: &[Planned]) -> EditResult<Vec<yrs::MapRef>> {
    steps
        .iter()
        .filter_map(|planned| match &planned.effect {
            Some(Effect::Control(ControlFill::Inline {
                raw,
                drop_value: true,
                ..
            })) => Some((planned.story.as_str(), *raw)),
            Some(Effect::Control(ControlFill::Block {
                parent,
                raw,
                drop_value: true,
                ..
            })) => Some((parent.as_str(), *raw)),
            _ => None,
        })
        .map(|(story, raw)| {
            let text = story_ref(txn, story)?;
            crate::ops::embed::embed_map_at(&text, txn, raw)
                .map_err(|error| EditError::InvalidUpdate(error.to_string()))
        })
        .collect()
}

fn stale(version: DocumentVersion) -> EditRefusal {
    refusal(
        version,
        failure(
            EditFailureCode::StaleVersion,
            "the document changed while the batch was staged".to_owned(),
            None,
        ),
    )
}

/// The tables, controls and page or column breaks that stand behind the last paragraph mark of
/// `story_id`, where nothing else does.
fn block_end<T: ReadTxn>(doc: &EditingDoc, txn: &T, story_id: &str) -> Option<Vec<StorySegment>> {
    let mut segments = doc.story_segments_in(txn, story_id).ok()?;
    let is_mark = |segment: &StorySegment| matches!(segment.content, SegmentContent::Pilcrow(_));
    let end = segments.split_off(segments.iter().rposition(is_mark)? + 1);
    let is_block = |segment: &StorySegment| {
        matches!(&segment.content, SegmentContent::OtherEmbed { kind, .. }
            if crate::segments::is_block_embed(kind))
    };
    (!end.is_empty() && end.iter().all(is_block)).then_some(end)
}

/// Checks the staged stories are well formed and the minted paragraph ids are unique.
fn validate_stage(
    before: &EditingDoc,
    stage: &EditingDoc,
    executed: &[Option<Executed>],
    changed_stories: &[String],
) -> Result<(), EditFailure> {
    let (before_txn, txn) = (before.yrs_doc().transact(), stage.yrs_doc().transact());
    let malformed = |message: String| failure(EditFailureCode::Unsupported, message, None);
    let mut ids: Vec<String> = Vec::new();
    for story_id in changed_stories {
        let Ok(story) = story_ref(&txn, story_id) else {
            return Err(malformed(format!(
                "story {story_id:?} vanished while staging"
            )));
        };
        let pilcrows = crate::pilcrows(&story, &txn);
        let len = yrs::Text::len(&story, &txn);
        let ends_in_mark = pilcrows.last().is_some_and(|(index, _)| index + 1 == len);
        let keeps_its_end = || {
            let end = block_end(stage, &txn, story_id);
            end.is_some() && end == block_end(before, &before_txn, story_id)
        };
        if !ends_in_mark && !keeps_its_end() {
            return Err(malformed(format!(
                "story {story_id:?} would no longer end in a paragraph mark"
            )));
        }
        ids.extend(
            pilcrows
                .iter()
                .filter_map(|(_, map)| crate::map_string(map, &txn, crate::PARA_ID)),
        );
    }
    let minted: Vec<&String> = executed
        .iter()
        .flatten()
        .flat_map(|outcome| &outcome.new_ids)
        .collect();
    if minted.len() > MAX_INSERTED_PARAGRAPHS {
        return Err(paragraph_limit());
    }
    if minted
        .iter()
        .any(|id| ids.iter().filter(|existing| existing == id).count() > 1)
    {
        return Err(malformed(
            "a minted paragraph id collides with an existing paragraph".to_owned(),
        ));
    }
    Ok(())
}

/// Integrates the staged update into an untouched copy of the base, in the stage's GC mode, and
/// checks it reproduces the staged stories; adoption then cannot meet a failure the rehearsal did
/// not.
fn rehearse(
    client_id: u64,
    base: &[u8],
    update: &[u8],
    stage: &EditingDoc,
    changed_stories: &[String],
) -> EditResult<()> {
    let rehearsal = EditingDoc::build(client_id, stage.keeps_deleted());
    rehearsal.apply_verbatim_v1(base)?;
    rehearsal.apply_verbatim_v1(update)?;
    let pending = {
        let txn = rehearsal.yrs_doc().transact();
        txn.store().pending_update().is_some() || txn.store().pending_ds().is_some()
    };
    let diverged = pending
        || rehearsal.yrs_doc().transact().state_vector()
            != stage.yrs_doc().transact().state_vector()
        || changed_stories
            .iter()
            .any(|story| rehearsal.story_segments(story).ok() != stage.story_segments(story).ok());
    if diverged {
        return Err(EditError::InvalidUpdate(
            "the rehearsed adoption diverged from the staged batch".to_owned(),
        ));
    }
    Ok(())
}

#[cfg(test)]
mod direct_tests {
    use std::sync::Arc;

    use yrs::{Any, Map};

    use super::*;

    fn client_update(client: u64) -> Vec<u8> {
        let doc = yrs::Doc::with_client_id(client);
        let map = doc.get_or_insert_map("clients");
        let mut txn = doc.transact_mut();
        map.insert(&mut txn, client.to_string(), client as f64);
        txn.encode_update_v1()
    }

    #[test]
    fn rehearsal_compares_state_vectors_not_their_byte_order() {
        let base = client_update(1);
        let update = client_update(5);
        let rehearsed = EditingDoc::build(9002, false);
        rehearsed.apply_verbatim_v1(&base).unwrap();
        rehearsed.apply_verbatim_v1(&update).unwrap();
        let stage = EditingDoc::build(9003, false);
        stage.apply_verbatim_v1(&update).unwrap();
        stage.apply_verbatim_v1(&base).unwrap();
        assert_ne!(
            rehearsed.encode_state_vector_v1(),
            stage.encode_state_vector_v1()
        );
        rehearse(9004, &base, &update, &stage, &[]).unwrap();
    }

    const DATE: &str = "2026-09-24T12:00:00Z";

    fn document() -> EditingDoc {
        let doc = EditingDoc::new(9001);
        doc.create_story_with_paragraph_id("body", "p", "Alpha beta gamma", "Normal", "left")
            .unwrap();
        doc
    }

    fn step() -> EditStep {
        EditStep::new(EditOperation::ReplaceText {
            runs: None,
            target: TextTarget::Range(text_range("body", "p", 6, "p", 10)),
            text: "BETA".to_owned(),
        })
    }

    fn normalized<T: Serialize>(outcome: &T) -> Value {
        let mut value = serde_json::to_value(outcome).unwrap();
        for key in ["baseVersion", "version"] {
            if value.get(key).is_some() {
                value[key] = Value::String("version".to_owned());
            }
        }
        value
    }

    fn assert_versions(
        doc: &EditingDoc,
        base_version: &DocumentVersion,
        epoch: u64,
        outcome: &Result<EditApplication, EditRefusal>,
    ) {
        let applied = match outcome {
            Ok(result) => {
                assert_eq!(&result.base_version, base_version);
                assert_eq!(result.version, doc.version());
                assert_eq!(&result.version != base_version, result.applied);
                result.applied
            }
            Err(refusal) => {
                assert_eq!(&refusal.version, base_version);
                assert_eq!(refusal.version, doc.version());
                false
            }
        };
        assert_eq!(doc.committed_epoch() - epoch, u64::from(applied));
    }

    fn apply_text_steps(
        doc: &EditingDoc,
        steps: &[BatchStep<'_>],
        history: &UndoSession,
        staging_limit: usize,
    ) -> Result<EditApplication, EditRefusal> {
        let base_version = doc.version();
        let epoch = doc.committed_epoch();
        let outcome = doc
            .apply_steps(
                &base_version,
                EditSource::Host,
                EditHistory::None,
                steps,
                history,
                staging_limit,
            )
            .unwrap();
        assert_versions(doc, &base_version, epoch, &outcome);
        outcome
    }

    fn assert_replica_fallback(prepare: impl Fn(&EditingDoc), step: EditStep) {
        let direct = document();
        let replica = document();
        for doc in [&direct, &replica] {
            prepare(doc);
        }
        assert_replica_fallback_docs(direct, replica, vec![step]);
    }

    fn assert_replica_fallback_docs(direct: EditingDoc, replica: EditingDoc, steps: Vec<EditStep>) {
        assert_eq!(
            direct.encode_state_as_update_v1(),
            replica.encode_state_as_update_v1()
        );
        direct.set_direct_batches(true);
        let revisions = [
            direct.stories_changed_since(0).0,
            replica.stories_changed_since(0).0,
        ];
        let steps: Vec<_> = steps.iter().map(BatchStep::Edit).collect();
        let a = apply_text_steps(&direct, &steps, &UndoSession::new(), MAX_STAGING_BYTES).unwrap();
        let b = apply_text_steps(&replica, &steps, &UndoSession::new(), MAX_STAGING_BYTES).unwrap();
        assert!(a.applied);
        assert_eq!(normalized(&a), normalized(&b));
        assert_eq!(a.changed_stories, b.changed_stories);
        let changed = direct.stories_changed_since(revisions[0]).1;
        assert_eq!(changed, replica.stories_changed_since(revisions[1]).1);
        assert!(!a.changed_stories.is_empty());
        assert!(
            a.changed_stories
                .iter()
                .all(|story| changed.contains(story))
        );
        assert_eq!(direct.direct_batches_applied(), 0);
        assert_eq!(replica.direct_batches_applied(), 0);
        let story_ids: Vec<_> = {
            let txn = direct.yrs_doc().transact();
            let stories = txn.get_map(crate::STORIES).unwrap();
            crate::live_stories(&stories, &txn)
                .map(|(id, _)| id.to_owned())
                .collect()
        };
        for story_id in story_ids {
            assert_eq!(
                direct.story_segments(&story_id).unwrap(),
                replica.story_segments(&story_id).unwrap(),
                "story {story_id}"
            );
        }
        assert_eq!(
            direct.encode_state_as_update_v1(),
            replica.encode_state_as_update_v1()
        );
        assert_eq!(
            yrs::StateVector::decode_v1(&direct.encode_state_vector_v1()).unwrap(),
            yrs::StateVector::decode_v1(&replica.encode_state_vector_v1()).unwrap()
        );
    }

    #[test]
    fn formatted_declared_root_sequence_uses_replica_path() {
        assert_replica_fallback(
            |doc| {
                doc.create_story_with_paragraph_id("header", "h", "Header", "Normal", "left")
                    .unwrap();
                {
                    let mut txn = doc.yrs_doc().transact_mut();
                    story_ref(&txn, "header").unwrap().format(
                        &mut txn,
                        0,
                        0,
                        HashMap::from([("bold".into(), Any::Bool(true))]),
                    );
                }
                let text = doc.yrs_doc().get_or_insert_text(crate::COMMENTS);
                text.insert_with_attributes(
                    &mut doc.yrs_doc().transact_mut(),
                    0,
                    "root text",
                    HashMap::from([("bold".into(), Any::Bool(true))]),
                );
                doc.format_range(
                    &EditCtx::local("", ""),
                    StoryRange::new("body", 0, 5),
                    &crate::InlineFormatDelta {
                        bold: crate::Patch::Set(true),
                        ..Default::default()
                    },
                )
                .unwrap();
            },
            step(),
        );
    }

    #[test]
    fn unstable_format_values_use_replica_path() {
        for value in [Any::Buffer(Arc::from([1, 2, 3])), Any::BigInt(7)] {
            assert_replica_fallback(
                |doc| {
                    doc.insert_text(
                        &EditCtx::local("", ""),
                        Position::new("body", 0),
                        "marked",
                        FormatPolicy::Explicit(std::collections::BTreeMap::from([(
                            "opaque".to_owned(),
                            value.clone(),
                        )])),
                    )
                    .unwrap();
                    assert!(
                        doc.story_segments("body")
                            .unwrap()
                            .iter()
                            .any(|segment| { segment.attributes.get("opaque") == Some(&value) })
                    );
                },
                EditStep::new(EditOperation::InsertText {
                    runs: None,
                    target: TextTarget::Range(text_range("body", "p", 6, "p", 6)),
                    at: TargetEdge::Start,
                    text: "next".to_owned(),
                }),
            );
        }
    }

    #[test]
    fn admission_rejects_undeclared_roots() {
        for root in ["map", "text"] {
            let doc = document();
            if root == "map" {
                doc.yrs_doc().get_or_insert_map(root);
            } else {
                doc.yrs_doc().get_or_insert_text(root);
            }
            let plan = raw_plan(
                &doc,
                Effect::Insert {
                    at: 1,
                    runs: vec![OverlayRun::plain("x")],
                    ctx: EditCtx::local("", ""),
                },
                Shape::Raw { start: 1, len: 1 },
            );
            assert!(!direct_admissible(
                &doc,
                &doc.yrs_doc().transact(),
                &plan.steps
            ));
        }
    }

    #[test]
    fn direct_text_batches_preserve_document_properties() {
        let direct = document();
        let replica = document();
        for doc in [&direct, &replica] {
            doc.set_document_property(
                &EditCtx::local("", ""),
                "metadata",
                r#"{"finalSectionProperties":{"marginLeft":1440}}"#,
            )
            .unwrap();
        }
        let properties = direct.document_properties_json();
        direct.set_direct_batches(true);
        let edit = step();
        let steps = [BatchStep::Edit(&edit)];
        let a = apply_text_steps(&direct, &steps, &UndoSession::new(), usize::MAX).unwrap();
        let b = apply_text_steps(&replica, &steps, &UndoSession::new(), usize::MAX).unwrap();
        assert_eq!(normalized(&a), normalized(&b));
        assert_eq!(direct.direct_batches_applied(), 1);
        assert_eq!(direct.document_properties_json(), properties);
        assert_eq!(replica.document_properties_json(), properties);
        assert_eq!(
            direct.encode_state_as_update_v1(),
            replica.encode_state_as_update_v1()
        );
    }

    #[test]
    fn exact_staging_bound_preserves_refusals_and_admits_at_limit() {
        let direct = document();
        let replica = document();
        let base = direct.encode_state_as_update_v1();
        assert_eq!(base, replica.encode_state_as_update_v1());
        let n = base.len();
        assert_eq!(
            deterministic::fork_state_len_v1(&direct.yrs_doc().transact(), false),
            Some(n)
        );
        direct.set_direct_batches(true);
        let direct_history = UndoSession::new();
        let replica_history = UndoSession::new();
        let step = step();
        let steps = [BatchStep::Edit(&step)];
        let updates = Arc::new(AtomicU64::new(0));
        let observed = Arc::clone(&updates);
        let _sub = direct
            .yrs_doc()
            .observe_update_v1(move |_, _| {
                observed.fetch_add(1, Ordering::Relaxed);
            })
            .unwrap();
        let a = apply_text_steps(&direct, &steps, &direct_history, n - 1).unwrap_err();
        let b = apply_text_steps(&replica, &steps, &replica_history, n - 1).unwrap_err();
        assert_eq!(a.failure.code, EditFailureCode::LimitExceeded);
        assert_eq!(
            a.failure.message,
            format!("batches stage documents of at most {} bytes", n - 1)
        );
        assert_eq!(normalized(&a), normalized(&b));
        assert_eq!(base, direct.encode_state_as_update_v1());
        assert_eq!(base, replica.encode_state_as_update_v1());
        assert_eq!(direct.direct_batches_applied(), 0);
        assert_eq!(updates.load(Ordering::Relaxed), 0);
        let a = apply_text_steps(&direct, &steps, &direct_history, n).unwrap();
        let b = apply_text_steps(&replica, &steps, &replica_history, n).unwrap();
        assert!(a.applied);
        assert_eq!(normalized(&a), normalized(&b));
        assert_eq!(direct.direct_batches_applied(), 1);
        assert_eq!(replica.direct_batches_applied(), 0);
        assert_eq!(updates.load(Ordering::Relaxed), 1);
        assert_eq!(
            direct.story_segments("body").unwrap(),
            replica.story_segments("body").unwrap()
        );
        assert_eq!(direct.ids.drawn(), replica.ids.drawn());
        let direct = document();
        let replica = document();
        direct.set_direct_batches(true);
        let a = apply_text_steps(&direct, &steps, &UndoSession::new(), n + 1).unwrap();
        let b = apply_text_steps(&replica, &steps, &UndoSession::new(), n + 1).unwrap();
        assert!(a.applied);
        assert_eq!(normalized(&a), normalized(&b));
        assert_eq!(direct.direct_batches_applied(), 1);
        assert_eq!(
            direct.story_segments("body").unwrap(),
            replica.story_segments("body").unwrap()
        );
    }

    #[test]
    fn rich_replacement_uses_replica_path() {
        let direct = document();
        let replica = document();
        assert_eq!(
            direct.encode_state_as_update_v1(),
            replica.encode_state_as_update_v1()
        );
        direct.set_direct_batches(true);
        let rich = RichReplacement {
            story: "body".to_owned(),
            paragraph: 0,
            start: 6,
            end: 10,
            expect: EditGuard {
                text: "beta".to_owned(),
            },
            runs: vec![RichRun {
                text: "BETA".to_owned(),
                attrs: std::collections::BTreeMap::from([("bold".to_owned(), Any::Bool(true))]),
            }],
            suggest: EditSuggestion {
                author: "Ann".to_owned(),
                date: DATE.to_owned(),
            },
        };
        let steps = [BatchStep::Rich(&rich)];
        let a = apply_text_steps(&direct, &steps, &UndoSession::new(), MAX_STAGING_BYTES).unwrap();
        let b = apply_text_steps(&replica, &steps, &UndoSession::new(), MAX_STAGING_BYTES).unwrap();
        assert!(a.applied);
        assert_eq!(direct.direct_batches_applied(), 0);
        assert_eq!(normalized(&a), normalized(&b));
        assert_eq!(
            direct.story_segments("body").unwrap(),
            replica.story_segments("body").unwrap()
        );
    }

    #[test]
    fn synthetic_promotion_uses_replica_path() {
        fn synthetic() -> EditingDoc {
            let doc = EditingDoc::new(9001);
            doc.create_story_with_paragraph_id("body", "p", "", "Normal", "left")
                .unwrap();
            {
                let mut txn = doc.yrs_doc().transact_mut();
                let story = story_ref(&txn, "body").unwrap();
                let mark = crate::pilcrows(&story, &txn).pop().unwrap().1;
                mark.insert(
                    &mut txn,
                    crate::identity::PARA_ORIGIN,
                    crate::identity::SYNTHETIC,
                );
            }
            doc.forget_seen();
            doc
        }
        let direct = synthetic();
        let replica = synthetic();
        assert_eq!(
            direct.encode_state_as_update_v1(),
            replica.encode_state_as_update_v1()
        );
        {
            let txn = direct.yrs_doc().transact();
            let story = story_ref(&txn, "body").unwrap();
            assert!(crate::identity::would_promote_at(
                &direct, &txn, "body", &story, 0
            ));
        }
        direct.set_direct_batches(true);
        let step = EditStep::new(EditOperation::InsertText {
            runs: None,
            target: TextTarget::Range(text_range("body", "p", 0, "p", 0)),
            at: TargetEdge::Start,
            text: "text".to_owned(),
        });
        let steps = [BatchStep::Edit(&step)];
        let a = apply_text_steps(&direct, &steps, &UndoSession::new(), MAX_STAGING_BYTES).unwrap();
        let b = apply_text_steps(&replica, &steps, &UndoSession::new(), MAX_STAGING_BYTES).unwrap();
        assert_eq!(direct.direct_batches_applied(), 0);
        assert_eq!(normalized(&a), normalized(&b));
        assert_eq!(
            direct.story_segments("body").unwrap(),
            replica.story_segments("body").unwrap()
        );
        assert_eq!(
            direct.paragraph_identities().paragraphs,
            replica.paragraph_identities().paragraphs
        );
        let txn = direct.yrs_doc().transact();
        let story = story_ref(&txn, "body").unwrap();
        assert!(!crate::identity::would_promote_at(
            &direct, &txn, "body", &story, 4
        ));
    }

    fn raw_plan(doc: &EditingDoc, effect: Effect, shape: Shape) -> Plan {
        Plan {
            base_version: doc.version(),
            nonce: doc.version_nonce.load(Ordering::Relaxed),
            epoch: doc.epoch.load(Ordering::Relaxed),
            source: EditSource::Host,
            direct: true,
            first_numbered_refusal: None,
            steps: vec![Planned {
                index: 0,
                story: "body".to_owned(),
                target: EditTarget::Range(text_range("body", "p", 0, "p", 5)),
                claims: Vec::new(),
                touched: vec!["p".to_owned()],
                exclusive: false,
                effect: Some(effect),
                shape,
                removed: Vec::new(),
                new_paragraph_count: 0,
                suggest: true,
                control: None,
                also_changes: None,
                companion: false,
            }],
        }
    }

    fn raw_replica(doc: &EditingDoc, plan: Plan, history: &UndoSession) -> EditApplication {
        let base_version = doc.version();
        let epoch = doc.committed_epoch();
        let base = Base {
            update: doc.encode_state_as_update_v1(),
            state_vector: doc.yrs_doc().transact().state_vector(),
        };
        let staged = doc.stage(&plan, base).unwrap().unwrap();
        let receipts = {
            let txn = staged.stage.yrs_doc().transact();
            receipts(
                &mut Views::new(&staged.stage, &txn),
                &plan.steps,
                &staged.executed,
            )
        };
        history.add_undo_barrier();
        doc.yrs_doc()
            .transact_mut_with(HOST_ORIGIN)
            .apply_update(Update::decode_v1(&staged.update).unwrap())
            .unwrap();
        history.add_undo_barrier();
        doc.ids.adopt(&staged.stage.ids);
        let application = EditApplication {
            base_version: plan.base_version,
            version: doc.version(),
            applied: true,
            source: plan.source,
            changed_stories: staged.changed_stories,
            receipts,
        };
        assert_versions(doc, &base_version, epoch, &Ok(application.clone()));
        application
    }

    fn raw_export(doc: &EditingDoc) -> Vec<u8> {
        use serde_json::json;

        let bytes = ooxml_opc::rezip_parts(&[
            ("[Content_Types].xml".to_owned(), br#"<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Override PartName="/word/document.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"/></Types>"#.to_vec()),
            ("_rels/.rels".to_owned(), br#"<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="word/document.xml"/></Relationships>"#.to_vec()),
            ("word/document.xml".to_owned(), br#"<w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"><w:body><w:p/></w:body></w:document>"#.to_vec()),
        ]).unwrap();
        let mut paragraphs = Vec::new();
        let mut runs = Vec::new();
        for segment in doc.story_segments("body").unwrap() {
            match segment.content {
                crate::SegmentContent::Text(text) => {
                    let run = json!({"type": "run", "content": [{"type": "text", "text": text, "preserveSpace": true}]});
                    let revision = ["ins", "del"].into_iter().find_map(|key| {
                        let Any::Map(revision) = segment.attributes.get(key)? else {
                            return None;
                        };
                        let Any::String(id) = revision.get("id")? else {
                            return None;
                        };
                        let mut metadata = String::new();
                        Any::Map(Arc::clone(revision)).to_json(&mut metadata);
                        let mut info: Value = serde_json::from_str(&metadata).unwrap();
                        info["id"] = json!(id.rsplit(':').next().unwrap().parse::<u32>().unwrap());
                        Some((key, info))
                    });
                    runs.push(if let Some((key, info)) = revision {
                        json!({"type": if key == "ins" { "insertion" } else { "deletion" }, "info": info, "content": [run]})
                    } else { run });
                }
                crate::SegmentContent::Pilcrow(_) => {
                    paragraphs
                        .push(json!({"type": "paragraph", "content": std::mem::take(&mut runs)}));
                }
                _ => panic!("unexpected export embed"),
            }
        }
        let request: docx_parse::serializer::S13SaveRequest = serde_json::from_value(json!({
            "determinism": {"seed": "0".repeat(64), "now": "2000-01-01T00:00:00.000Z"},
            "document": {"content": paragraphs}, "relationshipEntries": [],
            "options": {"updateModifiedDate": false},
        }))
        .unwrap();
        docx_parse::serializer::write_docx_s13(request, &bytes).unwrap()
    }

    fn assert_host_edit_refuses_suggested_bold(operation: &str) {
        for direct in [false, true] {
            let source = document();
            source
                .split_paragraph(
                    &EditCtx::local("", ""),
                    source.paragraph_mark_position("p").unwrap(),
                    None,
                )
                .unwrap();
            let doc = EditingDoc::new(9005);
            let mut parts = ooxml_opc::unzip_parts(&raw_export(&source)).unwrap();
            if operation == "style" {
                parts.push((
                    "word/styles.xml".to_owned(),
                    br#"<w:styles xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"><w:style w:type="paragraph" w:styleId="Heading1"><w:name w:val="Heading 1"/><w:rPr><w:b/></w:rPr></w:style></w:styles>"#.to_vec(),
                ));
                parts.push((
                    "word/_rels/document.xml.rels".to_owned(),
                    br#"<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rIdStyles" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/styles" Target="styles.xml"/></Relationships>"#.to_vec(),
                ));
                let (_, types) = parts
                    .iter_mut()
                    .find(|(name, _)| name == "[Content_Types].xml")
                    .unwrap();
                *types = String::from_utf8(types.clone())
                    .unwrap()
                    .replace(
                        "</Types>",
                        r#"<Override PartName="/word/styles.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.styles+xml"/></Types>"#,
                    )
                    .into_bytes();
            }
            if operation == "fill" {
                let (_, body) = parts
                    .iter_mut()
                    .find(|(name, _)| name == "word/document.xml")
                    .unwrap();
                *body = br#"<w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"><w:body><w:sdt><w:sdtPr><w:tag w:val="note"/></w:sdtPr><w:sdtContent><w:p><w:r><w:t>Alpha beta gamma</w:t></w:r></w:p></w:sdtContent></w:sdt><w:p/></w:body></w:document>"#.to_vec();
            }
            crate::seed_from_docx(&doc, &ooxml_opc::rezip_parts(&parts).unwrap()).unwrap();
            doc.set_direct_batches(direct);
            let story = if operation == "fill" {
                let txn = doc.yrs_doc().transact();
                crate::content_controls::Inventory::build(&doc, &txn)
                    .unwrap()
                    .records
                    .iter()
                    .find_map(|record| match &record.site {
                        Site::Block { child, .. } => Some(child.clone()),
                        _ => None,
                    })
                    .unwrap()
            } else {
                "body".to_owned()
            };
            let para_id = doc.paragraphs(&story).unwrap()[0].para_id.clone();
            doc.toggle_format(
                &EditCtx::local("Ada", DATE).suggesting(),
                StoryRange::new(&story, 0, 5),
                crate::SimpleFormat::Bold,
            )
            .unwrap();
            let revisions = doc.list_revisions().unwrap();
            assert_eq!(revisions.len(), 1);
            assert_eq!(
                revisions[0].change.kind,
                crate::ChangeKind::RunPropertiesChanged
            );
            let before = doc.encode_state_as_update_v1();
            let target = TextTarget::Search {
                text: "Alpha".to_owned(),
                within: SearchScope::Story {
                    story: "body".to_owned(),
                },
                view: EditTextView::Accepted,
            };
            let step = EditStep::new(match operation {
                "replace" => EditOperation::ReplaceText {
                    target,
                    text: "Hi".to_owned(),
                    runs: None,
                },
                "delete" => EditOperation::DeleteText { target },
                "paragraphs" => EditOperation::DeleteParagraphs {
                    story: "body".to_owned(),
                    first_para_id: para_id.clone(),
                    last_para_id: para_id,
                },
                "format" => EditOperation::FormatText {
                    target,
                    set: Some(serde_json::Map::from_iter([(
                        "italic".to_owned(),
                        Value::Bool(true),
                    )])),
                    clear: None,
                    on_unsupported: OnUnsupported::default(),
                },
                "style" => EditOperation::SetParagraphStyle {
                    target: ParagraphTarget { story, para_id },
                    style_id: "Heading1".to_owned(),
                },
                "fill" => EditOperation::SetContentControlText {
                    target: ContentControlSelector::Tag {
                        tag: "note".to_owned(),
                    },
                    text: "Updated".to_owned(),
                },
                _ => unreachable!(),
            });
            let refusal = apply_text_steps(
                &doc,
                &[BatchStep::Edit(&step)],
                &UndoSession::new(),
                MAX_STAGING_BYTES,
            )
            .unwrap_err();

            assert_eq!(
                refusal.failure.code,
                EditFailureCode::TrackedRevisionConflict
            );
            assert_eq!(doc.encode_state_as_update_v1(), before);
            assert_eq!(doc.list_revisions().unwrap(), revisions);
        }
    }

    #[test]
    fn host_replace_refuses_live_run_property_changes() {
        assert_host_edit_refuses_suggested_bold("replace");
    }

    #[test]
    fn host_delete_refuses_live_run_property_changes() {
        assert_host_edit_refuses_suggested_bold("delete");
    }

    #[test]
    fn host_delete_paragraphs_refuses_live_run_property_changes() {
        assert_host_edit_refuses_suggested_bold("paragraphs");
    }

    #[test]
    fn host_format_refuses_live_run_property_changes() {
        assert_host_edit_refuses_suggested_bold("format");
    }

    #[test]
    fn host_style_refuses_live_run_property_changes() {
        assert_host_edit_refuses_suggested_bold("style");
    }

    #[test]
    fn host_block_fill_refuses_live_run_property_changes() {
        assert_host_edit_refuses_suggested_bold("fill");
    }

    fn assert_host_edit_keeps_suggested_bold(operation: &str) {
        for direct in [false, true] {
            let doc = EditingDoc::new(9005);
            crate::seed_from_docx(&doc, &raw_export(&document())).unwrap();
            doc.set_direct_batches(direct);
            doc.toggle_format(
                &EditCtx::local("Ada", DATE).suggesting(),
                StoryRange::new("body", 0, 5),
                crate::SimpleFormat::Bold,
            )
            .unwrap();
            let revision = doc.list_revisions().unwrap().remove(0);
            let target = |text: &str| TextTarget::Search {
                text: text.to_owned(),
                within: SearchScope::Story {
                    story: "body".to_owned(),
                },
                view: EditTextView::Accepted,
            };
            let mut step = EditStep::new(match operation {
                "insert" => EditOperation::InsertText {
                    target: target("Alpha"),
                    at: TargetEdge::End,
                    text: "!".to_owned(),
                    runs: None,
                },
                "replace" => EditOperation::ReplaceText {
                    target: target(" beta gamma"),
                    text: " next".to_owned(),
                    runs: None,
                },
                "section" => EditOperation::SetSectionProperties {
                    section: "final".to_owned(),
                    properties: serde_json::json!({"orientation": "landscape"}),
                },
                "format" => EditOperation::FormatText {
                    target: target("Alpha"),
                    set: Some(serde_json::Map::from_iter([(
                        "italic".to_owned(),
                        Value::Bool(true),
                    )])),
                    clear: None,
                    on_unsupported: OnUnsupported::default(),
                },
                _ => unreachable!(),
            });
            if matches!(operation, "replace" | "format") {
                step.suggest = Some(EditSuggestion {
                    author: "Ada".to_owned(),
                    date: DATE.to_owned(),
                });
            }
            let outcome = apply_text_steps(
                &doc,
                &[BatchStep::Edit(&step)],
                &UndoSession::new(),
                MAX_STAGING_BYTES,
            )
            .unwrap();
            assert!(outcome.applied);
            assert!(doc.list_revisions().unwrap().iter().any(|current| {
                current.change.revision_id == revision.change.revision_id
                    && current.change.kind == crate::ChangeKind::RunPropertiesChanged
            }));
            let context = doc
                .selection_context(&StoryRange::new("body", 0, 5))
                .unwrap();
            assert_eq!(context.bold, crate::TriState::On);
            if operation == "format" {
                assert_eq!(context.italic, crate::TriState::On);
            }
        }
    }

    #[test]
    fn host_insert_at_suggested_formatting_end_succeeds() {
        assert_host_edit_keeps_suggested_bold("insert");
    }

    #[test]
    fn host_suggested_replace_adjacent_to_suggested_formatting_succeeds() {
        assert_host_edit_keeps_suggested_bold("replace");
    }

    #[test]
    fn host_section_properties_over_suggested_formatting_succeed() {
        assert_host_edit_keeps_suggested_bold("section");
    }

    #[test]
    fn host_suggested_format_over_suggested_formatting_succeeds() {
        assert_host_edit_keeps_suggested_bold("format");
    }

    #[test]
    fn direct_executor_reuses_revisions_and_removes_owned_insertions() {
        for deleting in [false, true] {
            let seed = document();
            let ctx = EditCtx::local("Ann", DATE).suggesting();
            let split = seed
                .split_paragraph(
                    &EditCtx::local("", ""),
                    seed.paragraph_mark_position("p").unwrap(),
                    None,
                )
                .unwrap();
            seed.insert_text(
                &EditCtx::local("", ""),
                seed.paragraph_mark_position(&split.second_para_id).unwrap(),
                "Other",
                FormatPolicy::Inherit,
            )
            .unwrap();
            let previous = seed
                .insert_text(
                    &ctx,
                    Position::new("body", 0),
                    "owned",
                    FormatPolicy::Inherit,
                )
                .unwrap()
                .revision_ids;
            let state = seed.encode_state_as_update_v1();
            let [direct, replica] = [(), ()].map(|_| {
                let doc = EditingDoc::new(9001);
                doc.apply_update_v1(&state).unwrap();
                doc
            });
            let direct_history = UndoSession::new();
            let replica_history = UndoSession::new();
            for (doc, history) in [(&direct, &direct_history), (&replica, &replica_history)] {
                history.track(doc);
                doc.insert_text(
                    &EditCtx::local("User", DATE),
                    doc.paragraph_mark_position("p").unwrap(),
                    "!",
                    FormatPolicy::Inherit,
                )
                .unwrap();
            }
            assert_eq!(
                direct.encode_state_as_update_v1(),
                replica.encode_state_as_update_v1()
            );
            let base = direct.encode_state_as_update_v1();
            let before_len = direct.story_len("body").unwrap();
            let peer = EditingDoc::new(9002);
            peer.apply_update_v1(&base).unwrap();
            let known = peer.encode_state_vector_v1();
            let counts = [Arc::new(AtomicU64::new(0)), Arc::new(AtomicU64::new(0))];
            let _subs: Vec<_> = [&direct, &replica]
                .into_iter()
                .zip(&counts)
                .map(|(doc, count)| {
                    let count = Arc::clone(count);
                    doc.yrs_doc()
                        .observe_update_v1(move |_, _| {
                            count.fetch_add(1, Ordering::Relaxed);
                        })
                        .unwrap()
                })
                .collect();
            direct.set_direct_batches(true);
            let plan = |doc| {
                if deleting {
                    raw_plan(
                        doc,
                        Effect::Delete {
                            start: 0,
                            end: 5,
                            ctx: ctx.clone(),
                        },
                        Shape::Raw { start: 0, len: 0 },
                    )
                } else {
                    raw_plan(
                        doc,
                        Effect::Insert {
                            at: 5,
                            runs: vec![OverlayRun::plain("next")],
                            ctx: ctx.clone(),
                        },
                        Shape::Raw { start: 5, len: 4 },
                    )
                }
            };
            assert!(direct_admissible(
                &direct,
                &direct.yrs_doc().transact(),
                &plan(&direct).steps
            ));
            let base_version = direct.version();
            let epoch = direct.committed_epoch();
            let outcome = direct.apply_direct(plan(&direct), &direct_history).unwrap();
            assert_versions(&direct, &base_version, epoch, &outcome);
            let a = outcome.unwrap();
            let b = raw_replica(&replica, plan(&replica), &replica_history);
            assert_eq!(direct.direct_batches_applied(), 1);
            assert_eq!(replica.direct_batches_applied(), 0);
            assert_eq!(normalized(&a), normalized(&b));
            assert_eq!(counts[0].load(Ordering::Relaxed), 1);
            assert_eq!(counts[1].load(Ordering::Relaxed), 1);
            assert_eq!(raw_export(&direct), raw_export(&replica));
            if deleting {
                assert_eq!(
                    direct.paragraphs("body").unwrap()[0].text,
                    "Alpha beta gamma!"
                );
                assert_eq!(direct.story_len("body").unwrap(), before_len - 5);
            } else {
                assert_eq!(a.receipts[0].revision_ids, previous);
            }
            assert_eq!(direct.ids.drawn(), replica.ids.drawn());
            assert_eq!(
                direct.story_segments("body").unwrap(),
                replica.story_segments("body").unwrap()
            );
            assert_eq!(
                direct.paragraph_identities().paragraphs,
                replica.paragraph_identities().paragraphs
            );
            assert!(direct_history.undo());
            assert!(replica_history.undo());
            assert_eq!(
                direct.story_segments("body").unwrap(),
                replica.story_segments("body").unwrap()
            );
            assert_eq!(raw_export(&direct), raw_export(&replica));
            assert!(direct_history.redo());
            assert!(replica_history.redo());
            assert_eq!(
                direct.story_segments("body").unwrap(),
                replica.story_segments("body").unwrap()
            );
            assert_eq!(raw_export(&direct), raw_export(&replica));
            for paragraph in peer.paragraphs("body").unwrap() {
                peer.insert_text(
                    &EditCtx::local("Peer", DATE),
                    peer.paragraph_mark_position(&paragraph.para_id).unwrap(),
                    " remote",
                    FormatPolicy::Inherit,
                )
                .unwrap();
            }
            let remote = peer.encode_diff_v1(&known).unwrap();
            direct.apply_update_v1(&remote).unwrap();
            replica.apply_update_v1(&remote).unwrap();
            assert_eq!(
                direct.story_segments("body").unwrap(),
                replica.story_segments("body").unwrap()
            );
            assert_eq!(raw_export(&direct), raw_export(&replica));
            assert_eq!(
                counts[0].load(Ordering::Relaxed),
                counts[1].load(Ordering::Relaxed)
            );
        }
    }

    #[test]
    fn admission_requires_paragraph_bounds_and_rejects_companions() {
        let doc = EditingDoc::new(9001);
        doc.seed_story(
            "body",
            &[
                crate::SeedParagraph {
                    text: "one".to_owned(),
                    p_style: "Normal".to_owned(),
                    alignment: "left".to_owned(),
                },
                crate::SeedParagraph {
                    text: "two".to_owned(),
                    p_style: "Normal".to_owned(),
                    alignment: "left".to_owned(),
                },
            ],
        )
        .unwrap();
        let txn = doc.yrs_doc().transact();
        for (start, end, admitted) in [
            (0, 3, true),
            (3, 3, true),
            (4, 7, true),
            (0, 4, false),
            (2, 5, false),
            (7, 8, false),
        ] {
            let plan = raw_plan(
                &doc,
                Effect::Replace {
                    start,
                    end,
                    runs: vec![OverlayRun::plain("x")],
                    ctx: EditCtx::local("", ""),
                },
                Shape::Replacement { start, len: 1 },
            );
            assert_eq!(direct_admissible(&doc, &txn, &plan.steps), admitted);
        }
        let mut plan = raw_plan(
            &doc,
            Effect::Insert {
                at: 1,
                runs: vec![OverlayRun::plain("x")],
                ctx: EditCtx::local("", ""),
            },
            Shape::Raw { start: 1, len: 1 },
        );
        plan.steps[0].companion = true;
        assert!(!direct_admissible(&doc, &txn, &plan.steps));
        plan.steps[0].companion = false;
        plan.steps[0].story = "missing".to_owned();
        assert!(!direct_admissible(&doc, &txn, &plan.steps));
        drop(txn);
        {
            let mut txn = doc.yrs_doc().transact_mut();
            story_ref(&txn, "body").unwrap().insert(&mut txn, 8, "tail");
        }
        plan.steps[0].story = "body".to_owned();
        assert!(!direct_admissible(
            &doc,
            &doc.yrs_doc().transact(),
            &plan.steps
        ));
    }

    fn seeded_pair(paragraphs: &[&str], prepare: impl Fn(&EditingDoc)) -> [EditingDoc; 2] {
        let seed = EditingDoc::new(9001);
        seed.seed_story(
            "body",
            &paragraphs
                .iter()
                .map(|text| crate::SeedParagraph {
                    text: (*text).to_owned(),
                    p_style: "Normal".to_owned(),
                    alignment: "left".to_owned(),
                })
                .collect::<Vec<_>>(),
        )
        .unwrap();
        let state = seed.encode_state_as_update_v1();
        [(), ()].map(|_| {
            let doc = EditingDoc::new(9001);
            doc.apply_update_v1(&state).unwrap();
            prepare(&doc);
            doc
        })
    }

    fn format_body(doc: &EditingDoc, ranges: &[(u32, u32, &str, Any)]) {
        let mut txn = doc.yrs_doc().transact_mut();
        let story = story_ref(&txn, "body").unwrap();
        for (start, len, key, value) in ranges {
            story.format(
                &mut txn,
                *start,
                *len,
                HashMap::from([((*key).into(), value.clone())]),
            );
        }
    }

    fn delete_in(paragraph: &str, start: u32, end: u32) -> EditStep {
        EditStep::new(EditOperation::DeleteText {
            target: TextTarget::Range(text_range("body", paragraph, start, paragraph, end)),
        })
    }

    #[test]
    fn unstable_following_paragraph_format_uses_replica_path_for_plain_delete() {
        let [direct, replica] = seeded_pair(&["AB", "C"], |doc| {
            format_body(
                doc,
                &[
                    (0, 2, "italic", Any::Bool(true)),
                    (3, 1, "bold", Any::Number(f64::INFINITY)),
                ],
            );
        });
        assert_eq!(
            deterministic::fork_state_len_v1(&direct.yrs_doc().transact(), false),
            None
        );
        let paragraph = direct.paragraphs("body").unwrap()[0].para_id.clone();
        assert_replica_fallback_docs(direct, replica, vec![delete_in(&paragraph, 1, 2)]);
    }

    #[test]
    fn second_removal_in_a_story_uses_replica_path() {
        let [direct, replica] = seeded_pair(&["ABYX", "C"], |doc| {
            format_body(
                doc,
                &[
                    (0, 2, "italic", Any::Bool(true)),
                    (5, 1, "italic", Any::Bool(true)),
                ],
            );
        });
        assert!(deterministic::fork_state_len_v1(&direct.yrs_doc().transact(), false).is_some());
        let paragraph = direct.paragraphs("body").unwrap()[0].para_id.clone();
        assert_replica_fallback_docs(
            direct,
            replica,
            vec![delete_in(&paragraph, 3, 4), delete_in(&paragraph, 1, 3)],
        );
        let [direct, replica] = seeded_pair(&["ABYX", "C"], |doc| {
            format_body(doc, &[(0, 2, "italic", Any::Bool(true))]);
        });
        direct.set_direct_batches(true);
        let paragraph = direct.paragraphs("body").unwrap()[0].para_id.clone();
        let step = delete_in(&paragraph, 1, 3);
        let steps = [BatchStep::Edit(&step)];
        let a = apply_text_steps(&direct, &steps, &UndoSession::new(), MAX_STAGING_BYTES).unwrap();
        let b = apply_text_steps(&replica, &steps, &UndoSession::new(), MAX_STAGING_BYTES).unwrap();
        assert_eq!(normalized(&a), normalized(&b));
        assert_eq!(direct.direct_batches_applied(), 1);
        assert_eq!(
            direct.story_segments("body").unwrap(),
            replica.story_segments("body").unwrap()
        );
    }

    #[test]
    fn retained_deleted_text_takes_the_direct_path() {
        let [direct, replica] = seeded_pair(&["ABX", "C"], |_| {});
        let histories = [&direct, &replica].map(|doc| {
            let history = doc.undo_manager();
            doc.delete_range(&EditCtx::local("User", DATE), StoryRange::new("body", 2, 3))
                .unwrap();
            let mut txn = doc.yrs_doc().transact_mut();
            let story = story_ref(&txn, "body").unwrap();
            let italic = HashMap::from([("italic".into(), Any::Bool(true))]);
            story.format(&mut txn, 0, 2, italic.clone());
            story.format(&mut txn, 3, 1, italic);
            history
        });
        assert_eq!(histories[0].undo_depth(), 1);
        assert_eq!(
            deterministic::fork_state_len_v1(&direct.yrs_doc().transact(), false),
            None
        );
        assert!(deterministic::fork_state_len_v1(&direct.yrs_doc().transact(), true).is_some());
        direct.set_direct_batches(true);
        let paragraph = direct.paragraphs("body").unwrap()[0].para_id.clone();
        let step = delete_in(&paragraph, 1, 2);
        let steps = [BatchStep::Edit(&step)];
        let a = apply_text_steps(&direct, &steps, &UndoSession::new(), MAX_STAGING_BYTES).unwrap();
        let b = apply_text_steps(&replica, &steps, &UndoSession::new(), MAX_STAGING_BYTES).unwrap();
        assert!(a.applied);
        assert_eq!(normalized(&a), normalized(&b));
        assert_eq!(direct.direct_batches_applied(), 1);
        assert_eq!(
            direct.story_segments("body").unwrap(),
            replica.story_segments("body").unwrap()
        );
        assert_eq!(
            direct.encode_state_as_update_v1(),
            replica.encode_state_as_update_v1()
        );
    }

    #[test]
    fn kept_deleted_content_takes_the_direct_path() {
        #[derive(Clone, Copy, Debug, PartialEq)]
        enum Track {
            BeforeLoad,
            AfterRemote,
            Never,
        }
        let ctx = EditCtx::local("User", DATE);
        let seed = EditingDoc::new(9002);
        let _seed_history = seed.undo_manager();
        let paragraphs =
            ["Alpha beta", "Gamma delta", "Epsilon zeta"].map(|text| crate::SeedParagraph {
                text: text.to_owned(),
                p_style: "Normal".to_owned(),
                alignment: "left".to_owned(),
            });
        seed.seed_story("body", &paragraphs).unwrap();
        seed.delete_range(&ctx, StoryRange::new("body", 0, 6))
            .unwrap();
        let state = seed.encode_state_as_update_v1();
        let peer = EditingDoc::new(9003);
        peer.apply_update_v1(&state).unwrap();
        peer.delete_range(&ctx, StoryRange::new("body", 5, 11))
            .unwrap();
        let remote = peer.encode_diff_v1(&seed.encode_state_vector_v1()).unwrap();
        let arm = |track: Track| {
            let doc = EditingDoc::new(9001);
            let history = UndoSession::new();
            if track == Track::BeforeLoad {
                history.track(&doc);
            }
            doc.apply_update_v1(&state).unwrap();
            doc.apply_update_v1(&remote).unwrap();
            if track == Track::AfterRemote {
                history.track(&doc);
            }
            doc.delete_range(&ctx, StoryRange::new("body", 11, 19))
                .unwrap();
            (doc, history)
        };
        for track in [Track::BeforeLoad, Track::AfterRemote, Track::Never] {
            for (paragraph, start, end, text) in
                [(0, 0, 4, "BETA"), (1, 0, 0, "new "), (2, 0, 4, "")]
            {
                let [(direct, direct_history), (replica, replica_history)] = [track; 2].map(&arm);
                let id = direct.paragraphs("body").unwrap()[paragraph]
                    .para_id
                    .clone();
                let target = TextTarget::Range(text_range("body", &id, start, &id, end));
                let text = text.to_owned();
                let step = EditStep::new(if start == end {
                    EditOperation::InsertText {
                        runs: None,
                        target,
                        at: TargetEdge::Start,
                        text,
                    }
                } else if text.is_empty() {
                    EditOperation::DeleteText { target }
                } else {
                    EditOperation::ReplaceText {
                        target,
                        text,
                        runs: None,
                    }
                });
                direct.set_direct_batches(true);
                let steps = [BatchStep::Edit(&step)];
                let a =
                    apply_text_steps(&direct, &steps, &direct_history, MAX_STAGING_BYTES).unwrap();
                let b = apply_text_steps(&replica, &steps, &replica_history, MAX_STAGING_BYTES)
                    .unwrap();
                assert!(a.applied);
                assert_eq!(
                    direct.direct_batches_applied(),
                    1,
                    "paragraph {paragraph}, {track:?}"
                );
                assert_eq!(normalized(&a), normalized(&b));
                assert_eq!(
                    direct.encode_state_vector_v1(),
                    replica.encode_state_vector_v1()
                );
                assert_eq!(
                    direct.encode_state_as_update_v1(),
                    replica.encode_state_as_update_v1()
                );
                assert_eq!(raw_export(&direct), raw_export(&replica));
            }
        }
    }

    #[test]
    fn forks_leave_the_direct_switch_off() {
        let doc = document();
        doc.set_direct_batches(true);
        let fork = doc.fork(&doc.encode_state_as_update_v1()).unwrap();
        assert!(!fork.direct_batches.load(Ordering::Relaxed));
        assert_eq!(fork.direct_batches_applied(), 0);
    }

    #[test]
    fn forks_keep_a_leading_format_marker() {
        use yrs::TextPrelim;

        let doc = EditingDoc::new(9002);
        let text = {
            let mut txn = doc.yrs_doc().transact_mut();
            let stories = txn.get_map(crate::STORIES).unwrap();
            let text = stories.insert(&mut txn, "body", TextPrelim::new("ABX"));
            let italic = yrs::types::Attrs::from([(Arc::from("italic"), Any::Bool(true))]);
            text.format(&mut txn, 0, 2, italic);
            text
        };
        {
            let mut txn = doc.yrs_doc().transact_mut();
            txn.apply_update(Update::new()).unwrap();
            text.remove_range(&mut txn, 0, 2);
        }
        let state = doc.encode_state_as_update_v1();
        let blocks = Update::decode_v1(&state).unwrap().to_string();
        assert!(blocks.contains("<italic=null>") && !blocks.contains("<italic=true>"));
        assert_eq!(doc.fork(&state).unwrap().encode_state_as_update_v1(), state);
    }
}
