//! Tracked body paragraphs, text edits and run formatting changes.

mod align;
mod compose;
mod fonts;
mod format;
mod options;
mod package;
mod resolve;
mod text;
mod verify;
mod xml;

use std::collections::{BTreeMap, HashMap};

use serde::{Deserialize, Serialize};
use serde_json::json;
use yrs::{ReadTxn, Transact};

/// For betteroffice-agents, no promise.
#[doc(hidden)]
pub use self::options::normalize_date;

use self::align::{Budget, Exhausted, Issue};
use self::format::{ComplexScript, Formats, RunStyles, View};
use self::package::InspectionBudget;
use self::xml::SourceParagraph;
use crate::batch::{
    BatchStep, EditGuard, EditHistory, EditSource, EditSuggestion, RichReplacement,
};
use crate::save::session::{SessionSaveError, SessionSaveOptions};
use crate::structured::Severity;
use crate::structured::source::sha256;
use crate::target::{EditTextView, StoryView, TextAtom};
use crate::{EditError, EditResult, EditingDoc, UndoSession};
use docx_parse::serializer::write_docx_s13_parts_with_report;
use docx_parse::{S13SourceParagraph, S13SourceParagraphs};

pub(crate) use crate::save::session::RevisionNumbers;
pub use options::{CompareLimits, CompareOptions, Granularity, UnsupportedPolicy};
pub(crate) use options::{CompareOptionsWire, ResolvedOptions};
pub(crate) use verify::ComparePostconditions;
pub(crate) use xml::{Namespaces, is_revision, word_ids};

const BODY: &str = "body";
/// The client id of the session the original is opened and compared in, as `compareDocx` uses.
const COMPARE_CLIENT_ID: u64 = 1;
/// The client id of the private session the revised package is read into.
const REVISED_CLIENT_ID: u64 = 2;

#[derive(Clone, Copy, Debug, Deserialize, Eq, PartialEq, Serialize)]
#[serde(rename_all = "camelCase")]
pub enum CompareInput {
    Original,
    Revised,
    Output,
}

/// A place in one of the inputs or the output: a part, an element-child path in it, and a
/// paragraph-local UTF-16 range.
#[derive(Clone, Debug, Deserialize, Eq, PartialEq, Serialize)]
#[serde(rename_all = "camelCase")]
pub struct CompareLocation {
    pub input: CompareInput,
    pub part: Option<String>,
    pub path: Option<Vec<u32>>,
    pub start: Option<u32>,
    pub end: Option<u32>,
}

pub(crate) fn location(
    input: CompareInput,
    part: Option<&str>,
    path: Option<Vec<u32>>,
) -> CompareLocation {
    CompareLocation {
        input,
        part: part.map(str::to_owned),
        path,
        start: None,
        end: None,
    }
}

#[derive(Clone, Copy, Debug, Deserialize, Eq, Hash, PartialEq, Serialize)]
#[serde(rename_all = "kebab-case")]
#[non_exhaustive]
pub enum CompareDiagnosticCode {
    InvalidOptions,
    InvalidDocx,
    ExistingRevisions,
    ParagraphInsertion,
    ParagraphDeletion,
    ParagraphMove,
    AmbiguousAlignment,
    TableChange,
    StructureChange,
    FieldChange,
    ObjectChange,
    ContentControlChange,
    FormattingChange,
    UnsupportedContent,
    UnsupportedFormatting,
    OutOfScopeChange,
    OpaquePartChange,
    ProvenanceUnavailable,
    AmbiguousIdentity,
    MetadataDifference,
    LimitExceeded,
    DiagnosticsTruncated,
    BatchRefused,
    SerializationFailed,
    RoundtripMismatch,
}

#[derive(Clone, Debug, Deserialize, Eq, PartialEq, Serialize)]
#[serde(rename_all = "camelCase")]
pub struct CompareDiagnostic {
    pub code: CompareDiagnosticCode,
    pub severity: Severity,
    pub message: String,
    pub locations: Vec<CompareLocation>,
}

#[derive(Clone, Copy, Debug, Deserialize, Eq, PartialEq, Serialize)]
#[serde(rename_all = "camelCase")]
pub enum ChangeKind {
    Insertion,
    Deletion,
    Replacement,
}

/// Paragraph-local UTF-16 range of an input's body paragraph.
#[derive(Clone, Debug, Deserialize, Eq, PartialEq, Serialize)]
#[serde(rename_all = "camelCase")]
pub struct CompareTextSpan {
    pub part: String,
    pub part_sha256: String,
    pub path: Vec<u32>,
    pub start: u32,
    pub end: u32,
    pub text: String,
}

#[derive(Clone, Debug, Deserialize, Eq, PartialEq, Serialize)]
#[serde(rename_all = "camelCase")]
pub struct ComparedChange {
    pub id: String,
    pub kind: ChangeKind,
    pub original: CompareTextSpan,
    pub revised: CompareTextSpan,
}

#[derive(Clone, Debug, Deserialize, Eq, PartialEq, Serialize)]
#[serde(rename_all = "camelCase")]
pub(crate) struct SourceParagraphTarget {
    pub path: Vec<u32>,
    pub block: usize,
}

/// The main-document paragraphs a save may replace, each revision's serialized ids, and a fixed
/// seed and clock.
#[derive(Clone, Debug, Deserialize, Eq, PartialEq, Serialize)]
#[serde(rename_all = "camelCase")]
pub(crate) struct SaveManifest {
    pub part_sha256: String,
    pub paragraphs: Vec<SourceParagraphTarget>,
    pub revision_ids: BTreeMap<String, RevisionNumbers>,
    pub seed: String,
    pub now: String,
}

pub(crate) enum CompareOutcome {
    Refused(Diagnostics),
    Unchanged(Diagnostics),
    Applied(Box<CompareApplied>),
    Composed(Settled, Option<Vec<u8>>),
}

/// A comparison's final result and its bridge JSON, `noop` marking a successful one that changed
/// nothing.
pub(crate) struct Settled {
    ok: bool,
    noop: bool,
    changes: Vec<ComparedChange>,
    diagnostics: Vec<CompareDiagnostic>,
    pub(crate) json: String,
}

impl Settled {
    /// Settles a result, refused instead when its JSON would exceed `max_bytes`.
    fn new(
        ok: bool,
        noop: bool,
        changes: Vec<ComparedChange>,
        diagnostics: Vec<CompareDiagnostic>,
        max_bytes: usize,
    ) -> Result<Self, serde_json::Error> {
        let json = serde_json::to_string(&match (ok, noop) {
            (true, true) => {
                json!({ "ok": true, "noop": true, "changes": changes, "diagnostics": diagnostics })
            }
            (true, false) => json!({ "ok": true, "changes": changes, "diagnostics": diagnostics }),
            (false, _) => json!({ "ok": false, "diagnostics": diagnostics }),
        })?;
        let size = json.len();
        if size <= max_bytes {
            return Ok(Self {
                ok,
                noop,
                changes,
                diagnostics,
                json,
            });
        }
        let diagnostics = vec![CompareDiagnostic {
            code: CompareDiagnosticCode::LimitExceeded,
            severity: Severity::Error,
            message: format!(
                "the comparison result needs {size} bytes, more than maxResultBytes ({max_bytes})"
            ),
            locations: Vec::new(),
        }];
        let json = serde_json::to_string(&json!({ "ok": false, "diagnostics": diagnostics }))?;
        Ok(Self {
            ok: false,
            noop: false,
            changes: Vec::new(),
            diagnostics,
            json,
        })
    }

    /// The typed result: `original` when nothing changed, else `saved`.
    fn into_result(self, original: &[u8], saved: Option<Vec<u8>>) -> CompareResult {
        match (self.ok, saved) {
            (true, Some(docx)) if !self.noop => CompareResult::Compared {
                docx,
                changes: self.changes,
                diagnostics: self.diagnostics,
            },
            (true, None) if self.noop => CompareResult::Compared {
                docx: original.to_vec(),
                changes: self.changes,
                diagnostics: self.diagnostics,
            },
            _ => CompareResult::Refused {
                diagnostics: self.diagnostics,
            },
        }
    }
}

impl CompareOutcome {
    /// Bridge JSON: the final result of a refusal or no-op, or the save manifest of applied
    /// changes, whose result [`CompareApplied::finish`] returns.
    pub(crate) fn to_json(&self, limits: &CompareLimits) -> Result<String, serde_json::Error> {
        match self {
            Self::Refused(diagnostics) | Self::Unchanged(diagnostics) => Settled::new(
                matches!(self, Self::Unchanged(_)),
                matches!(self, Self::Unchanged(_)),
                Vec::new(),
                diagnostics.items.clone(),
                limits.max_result_bytes,
            )
            .map(|settled| settled.json),
            Self::Applied(applied) => serde_json::to_string(&json!({
                "ok": true,
                "noop": false,
                "save": applied.manifest,
            })),
            Self::Composed(result, _) => Ok(result.json.clone()),
        }
    }
}

/// Inspection ends: a blocker under `unsupported: "fail"`, or work or diagnostics ran out.
pub(crate) struct Stop;

pub(crate) struct Diagnostics {
    pub(crate) items: Vec<CompareDiagnostic>,
    max: usize,
    policy: UnsupportedPolicy,
    blocked: bool,
    pub(crate) needs_composer: bool,
}

impl Diagnostics {
    fn new(max: usize, policy: UnsupportedPolicy) -> Self {
        Self {
            items: Vec::new(),
            max: max.max(1),
            policy,
            blocked: false,
            needs_composer: false,
        }
    }

    pub(crate) fn push(
        &mut self,
        code: CompareDiagnosticCode,
        severity: Severity,
        message: String,
        locations: Vec<CompareLocation>,
    ) -> Result<(), Stop> {
        let blocking = severity == Severity::Error;
        self.blocked |= blocking;
        if self.items.len() == self.max {
            self.blocked = true;
            if let Some(last) = self.items.last_mut() {
                *last = CompareDiagnostic {
                    code: CompareDiagnosticCode::DiagnosticsTruncated,
                    severity: Severity::Error,
                    message: format!(
                        "more than {} diagnostics; inspection stopped before it was complete",
                        self.max
                    ),
                    locations: Vec::new(),
                };
            }
            return Err(Stop);
        }
        self.items.push(CompareDiagnostic {
            code,
            severity,
            message,
            locations,
        });
        if blocking && self.policy == UnsupportedPolicy::Fail {
            return Err(Stop);
        }
        Ok(())
    }

    fn block(
        &mut self,
        code: CompareDiagnosticCode,
        message: impl Into<String>,
        locations: Vec<CompareLocation>,
    ) -> Result<(), Stop> {
        self.push(code, Severity::Error, message.into(), locations)
    }

    /// Records that a limit ended inspection.
    fn exhausted(&mut self, message: String) -> Stop {
        let _ = self.push(
            CompareDiagnosticCode::LimitExceeded,
            Severity::Error,
            message,
            Vec::new(),
        );
        self.blocked = true;
        Stop
    }

    fn budget(&mut self, exhausted: Exhausted, limits: &options::CompareLimits) -> Stop {
        self.exhausted(match exhausted {
            Exhausted::Alignment => format!(
                "paragraph alignment needs more than maxAlignmentCells ({})",
                limits.max_alignment_cells
            ),
            Exhausted::Diff => format!(
                "text comparison needs more than maxDiffCells ({})",
                limits.max_diff_cells
            ),
            Exhausted::Gap => format!(
                "more than {} consecutive paragraphs differ without an unchanged paragraph between them",
                options::MAX_GAP_PARAGRAPHS
            ),
        })
    }
}

/// One input package, inflated.
pub(crate) struct Package {
    pub input: CompareInput,
    pub parts: Vec<(String, Vec<u8>)>,
    pub content_types: HashMap<String, String>,
    pub document_part: String,
    pub document_sha256: String,
}

impl Package {
    fn name(&self) -> &'static str {
        match self.input {
            CompareInput::Original => "original",
            CompareInput::Revised => "revised",
            CompareInput::Output => "output",
        }
    }

    pub(crate) fn part(&self, path: &str) -> Option<&[u8]> {
        self.parts
            .iter()
            .find(|(name, _)| name == path)
            .map(|(_, bytes)| bytes.as_slice())
    }

    fn read(
        input: CompareInput,
        bytes: &[u8],
        limits: &options::CompareLimits,
        diagnostics: &mut Diagnostics,
    ) -> Result<Self, Stop> {
        let name = match input {
            CompareInput::Original => "original",
            CompareInput::Revised => "revised",
            CompareInput::Output => "output",
        };
        if let Some(message) = input_size_error(name, bytes.len(), limits.max_input_bytes) {
            return Err(diagnostics.exhausted(message));
        }
        let parts =
            match ooxml_opc::unzip_parts_with_limits(bytes, limits.max_expanded_bytes as u64) {
                Ok(parts) => parts,
                Err(message) if message.contains("inflated size exceeds") => {
                    return Err(diagnostics.exhausted(format!(
                        "the {name} document inflates to more than maxExpandedBytes ({})",
                        limits.max_expanded_bytes
                    )));
                }
                Err(message) => {
                    diagnostics.block(
                        CompareDiagnosticCode::InvalidDocx,
                        format!("the {name} document is not a readable DOCX package: {message}"),
                        vec![location(input, None, None)],
                    )?;
                    return Err(Stop);
                }
            };
        let Some(content_types) = package::content_types(&parts) else {
            diagnostics.block(
                CompareDiagnosticCode::InvalidDocx,
                format!(
                    "the {name} document's content types are unreadable or leave a part untyped"
                ),
                vec![location(input, Some("[Content_Types].xml"), None)],
            )?;
            return Err(Stop);
        };
        let limits = docx_parse::ParseLimits::default();
        let document_part = docx_parse::relationships::office_document_path(
            &parts,
            &mut docx_parse::ParseBudget::new(&limits),
        )
        .ok();
        let Some((document_part, sha)) = document_part.and_then(|path| {
            let sha = sha256(
                parts
                    .iter()
                    .find(|(name, _)| *name == path)
                    .map(|(_, bytes)| bytes)?,
            );
            Some((path, sha))
        }) else {
            diagnostics.block(
                CompareDiagnosticCode::InvalidDocx,
                format!("the {name} document has no main document part"),
                vec![location(input, None, None)],
            )?;
            return Err(Stop);
        };
        Ok(Self {
            input,
            parts,
            content_types,
            document_part,
            document_sha256: sha,
        })
    }

    fn at(&self, path: &[u32]) -> CompareLocation {
        location(self.input, Some(&self.document_part), Some(path.to_vec()))
    }

    fn span(&self, path: &[u32], range: std::ops::Range<u32>) -> CompareLocation {
        CompareLocation {
            start: Some(range.start),
            end: Some(range.end),
            ..self.at(path)
        }
    }
}

/// A top-level body block other than a paragraph.
struct OtherBlock {
    local: String,
    canonical: String,
    path: Vec<u32>,
}

impl OtherBlock {
    fn code(&self) -> CompareDiagnosticCode {
        match self.local.as_str() {
            "tbl" => CompareDiagnosticCode::TableChange,
            "sdt" => CompareDiagnosticCode::ContentControlChange,
            _ => CompareDiagnosticCode::StructureChange,
        }
    }

    fn label(&self) -> &str {
        match self.local.as_str() {
            "tbl" => "table",
            "sdt" => "content control",
            _ => "block",
        }
    }
}

struct BodyParagraph {
    /// Index among the body story's paragraphs in the session.
    session: usize,
    /// Index among the body's story blocks.
    block: usize,
    path: Vec<u32>,
    source: SourceParagraph,
    /// Effective run formatting per text unit, when the paragraph holds only text runs.
    formats: Option<Formats>,
    /// Each text unit's resolved complex-script bold and italic.
    complex_script: ComplexScript,
    text: String,
    atoms: Vec<TextAtom>,
}

/// An input's body: its non-paragraph blocks and the paragraphs between them.
struct Body {
    view: StoryView,
    others: Vec<OtherBlock>,
    segments: Vec<Vec<usize>>,
    paragraphs: Vec<BodyParagraph>,
    blocks: usize,
    /// The main document part with every body block as a placeholder, in canonical form.
    rest: String,
}

impl Body {
    fn same_frame(&self, other: &Self) -> bool {
        if self.blocks == other.blocks {
            return self.rest == other.rest;
        }
        if self.blocks == 0 || other.blocks == 0 {
            return self.rest.replace("<#block/>", "") == other.rest.replace("<#block/>", "");
        }
        fn runs(frame: &str) -> impl Iterator<Item = &str> {
            frame.split("<#block/>").filter(|piece| !piece.is_empty())
        }
        runs(&self.rest).eq(runs(&other.rest))
    }
}

fn read_body(
    package: &Package,
    doc: &EditingDoc,
    styles: &RunStyles,
    native_save: bool,
    diagnostics: &mut Diagnostics,
) -> Result<Body, Stop> {
    let unavailable = |diagnostics: &mut Diagnostics, message: &str| {
        let _ = diagnostics.block(
            CompareDiagnosticCode::ProvenanceUnavailable,
            message.to_owned(),
            vec![location(package.input, Some(&package.document_part), None)],
        );
        Stop
    };
    let parsed = package
        .part(&package.document_part)
        .and_then(|bytes| package::parse(bytes, &package.document_part));
    let Some(root) = parsed.as_ref().and_then(|document| document.root()) else {
        return Err(unavailable(
            diagnostics,
            "the main document part could not be read",
        ));
    };
    let mut ns = Namespaces::default();
    let root_mark = ns.enter(root);
    let Some((body_index, body)) = root
        .child_elements()
        .enumerate()
        .find(|(_, element)| ns.w_local(element) == Some("body"))
    else {
        return Err(unavailable(
            diagnostics,
            "the main document part has no body",
        ));
    };
    let body_mark = ns.enter(body);
    let view = StoryView::build(doc, &doc.yrs_doc().transact(), BODY, EditTextView::Accepted);
    let sources = doc.source_metadata().and_then(|source| {
        source
            .read()
            .provenance
            .paragraph_sources
            .get(BODY)
            .cloned()
    });
    let (Some(view), Some(sources)) = (view, sources) else {
        return Err(unavailable(
            diagnostics,
            "the body's source provenance is unavailable",
        ));
    };
    if sources.len() != view.paragraphs.len() {
        return Err(unavailable(
            diagnostics,
            "the body's paragraphs do not match their source provenance",
        ));
    }
    let mut sessions: HashMap<usize, usize> = HashMap::new();
    for (session, block) in sources.iter().enumerate() {
        if let Some(block) = block
            && sessions.insert(*block, session).is_some()
        {
            return Err(unavailable(
                diagnostics,
                "two body paragraphs claim one source paragraph",
            ));
        }
    }
    let blocks = docx_parse::story_block_elements(body);
    let (rest, spaces) = xml::body_skeleton(root, body_index, &blocks);
    if spaces.len() != blocks.len() {
        return Err(unavailable(diagnostics, "the body frame is incomplete"));
    }
    let mut result = Body {
        view,
        others: Vec::new(),
        segments: vec![Vec::new()],
        paragraphs: Vec::new(),
        blocks: blocks.len(),
        rest,
    };
    for (block, (relative, element)) in blocks.iter().enumerate() {
        let path: Vec<u32> = std::iter::once(body_index as u32)
            .chain(relative.iter().copied())
            .collect();
        ns.preserve_space = spaces[block];
        if ns.w_local(element) == Some("p") {
            let Some(&session) = sessions.get(&block) else {
                return Err(unavailable(
                    diagnostics,
                    "a source paragraph has no session paragraph",
                ));
            };
            let paragraph = &result.view.paragraphs[session];
            let (formats, complex_script) = styles
                .paragraph(element, &mut ns, View::Plain)
                .map_or((None, Vec::new()), |(formats, complex)| {
                    (Some(formats), complex)
                });
            result.paragraphs.push(BodyParagraph {
                session,
                block,
                path,
                source: xml::read_paragraph(element, &mut ns, native_save),
                formats,
                complex_script,
                text: paragraph.text.clone(),
                atoms: paragraph.atoms.clone(),
            });
            let index = result.paragraphs.len() - 1;
            if let Some(segment) = result.segments.last_mut() {
                segment.push(index);
            }
        } else {
            result.others.push(OtherBlock {
                local: element.local_name().to_owned(),
                canonical: xml::canonical_string(element, &mut ns),
                path,
            });
            result.segments.push(Vec::new());
        }
    }
    if sessions.len() != result.paragraphs.len() {
        return Err(unavailable(
            diagnostics,
            "a session paragraph has no source paragraph",
        ));
    }
    ns.leave(body_mark);
    ns.leave(root_mark);
    Ok(result)
}

/// Both inputs, read and seeded.
struct Inputs<'a> {
    original: &'a Package,
    revised: &'a Package,
    original_body: &'a Body,
    revised_body: &'a Body,
    styles: &'a RunStyles,
    options: &'a ResolvedOptions,
    compose: bool,
    same_frame: bool,
}

#[derive(Clone, Copy, Debug, Eq, PartialEq)]
enum Whole {
    Deletion,
    Insertion,
}

impl BodyParagraph {
    fn can_track_whole(&self, kind: Whole) -> bool {
        let blocker = match kind {
            Whole::Insertion => self.source.blocker.as_ref(),
            Whole::Deletion => self.source.edit_blocker(),
        };
        !self.source.section
            && self.formats.is_some()
            && self.source.text == self.text
            && blocker.is_none_or(|b| b.code == CompareDiagnosticCode::UnsupportedFormatting)
    }
}

struct PairDiff {
    original: usize,
    revised: usize,
    whole: Option<Whole>,
    mark: Option<Whole>,
    appended: bool,
    hunks: Vec<text::Hunk>,
    formatting: Vec<text::Hunk>,
}

fn same_unpreserved_spaces(original: &[u32], revised: &[u32], equal: &[text::Hunk]) -> bool {
    let mut spaces = original.iter().zip(revised).peekable();
    for span in equal {
        while let Some((&old, &new)) = spaces.next_if(|&(old, _)| *old < span.original.end) {
            if old < span.original.start || new != span.revised.start + (old - span.original.start)
            {
                return false;
            }
        }
    }
    original.len() == revised.len() && spaces.next().is_none()
}

/// Everything inspection established: the inputs and the supported text differences.
pub(crate) struct ComparisonInspection {
    original: Package,
    revised: Package,
    fonts: Option<fonts::Plan>,
    original_body: Body,
    revised_body: Body,
    pairs: Vec<PairDiff>,
}

fn inspect_pair(
    inputs: &Inputs<'_>,
    (left, right): (usize, usize),
    last: bool,
    mark: Option<Whole>,
    budget: &mut Budget,
    diagnostics: &mut Diagnostics,
) -> Result<Option<PairDiff>, Stop> {
    let o = &inputs.original_body.paragraphs[left];
    let r = &inputs.revised_body.paragraphs[right];
    let mut pair = PairDiff {
        original: left,
        revised: right,
        whole: None,
        mark,
        appended: false,
        hunks: Vec::new(),
        formatting: Vec::new(),
    };
    let (original, revised) = (inputs.original, inputs.revised);
    let both = || vec![original.at(&o.path), revised.at(&r.path)];
    let unsupported = |diagnostics: &mut Diagnostics, message| {
        diagnostics.block(CompareDiagnosticCode::UnsupportedContent, message, both())?;
        Ok(None)
    };
    if o.source.cdata != r.source.cdata {
        return unsupported(diagnostics, "a paragraph containing CDATA changed");
    }
    let spaces = (&o.source.unpreserved, &r.source.unpreserved);
    let space_change = "outer whitespace in a text element is preserved differently";
    let unpaired = |diagnostics: &mut Diagnostics, code, message: String, locations| {
        let replace =
            !last && o.can_track_whole(Whole::Deletion) && r.can_track_whole(Whole::Insertion);
        if !replace || !inputs.compose {
            diagnostics.needs_composer |= replace && inputs.same_frame;
            diagnostics.block(code, message, locations)?;
        }
        Ok(None)
    };
    let same_properties = mark.is_some() || o.source.ppr == r.source.ppr;
    if o.text == r.text {
        if spaces.0 != spaces.1 {
            return unsupported(diagnostics, space_change);
        }
        if !same_properties || !o.source.same_runs(&r.source) {
            let (code, message) = o.source.difference(&r.source);
            if code == CompareDiagnosticCode::FormattingChange
                && same_properties
                && [o, r].iter().all(|p| {
                    p.source.edit_blocker().is_none()
                        && p.source.text == p.text
                        && p.formats.is_some()
                })
                && o.source.units.len() == r.source.units.len()
                && o.source
                    .units
                    .iter()
                    .zip(&r.source.units)
                    .all(|(a, b)| a.atom == b.atom)
            {
                let all = 0..o.source.units.len() as u32;
                let span = text::Hunk {
                    original: all.clone(),
                    revised: all,
                };
                pair.formatting = text::formatting(&o.source, &r.source, &[span]);
                if !pair.formatting.is_empty() {
                    if inputs.compose {
                        return Ok(Some(pair));
                    }
                    diagnostics.needs_composer = inputs.same_frame;
                }
            }
            return unpaired(diagnostics, code, message, both());
        }
        return Ok(Some(pair));
    }
    for (package, paragraph) in [(original, o), (revised, r)] {
        if let Some(blocker) = paragraph.source.edit_blocker() {
            return unpaired(
                diagnostics,
                blocker.code,
                format!("a changed paragraph cannot be edited: {}", blocker.message),
                vec![package.at(&paragraph.path)],
            );
        }
    }
    if o.source.text != o.text
        || r.source.text != r.text
        || o.source.units.len() != o.text.encode_utf16().count()
        || r.source.units.len() != r.text.encode_utf16().count()
        || o.formats.is_none()
        || r.formats.is_none()
    {
        diagnostics.block(
            CompareDiagnosticCode::ProvenanceUnavailable,
            "a changed paragraph's source text does not match its session text",
            both(),
        )?;
        return Ok(None);
    }
    if !same_properties {
        return unpaired(
            diagnostics,
            CompareDiagnosticCode::FormattingChange,
            "paragraph properties changed on a paragraph whose text changed".into(),
            both(),
        );
    }
    let limits = &inputs.options.limits;
    let diff = text::diff_paragraphs(
        (&o.text, &o.atoms),
        (&r.text, &r.atoms),
        inputs.options.granularity,
        budget,
    )
    .map_err(|exhausted| diagnostics.budget(exhausted, limits))?;
    if !same_unpreserved_spaces(spaces.0, spaces.1, &diff.equal) {
        return unsupported(diagnostics, space_change);
    }
    let mut retained = diff.equal;
    for hunk in &diff.hunks {
        let original_text = text::slice(&o.text, hunk.original.clone());
        let revised_text = text::slice(&r.text, hunk.revised.clone());
        if original_text.contains('\u{FFFC}') || revised_text.contains('\u{FFFC}') {
            return unpaired(
                diagnostics,
                CompareDiagnosticCode::UnsupportedContent,
                "a line break or other inline object is inserted or deleted".into(),
                vec![
                    original.span(&o.path, hunk.original.clone()),
                    revised.span(&r.path, hunk.revised.clone()),
                ],
            );
        }
        if !original_text.is_empty() && !revised_text.is_empty() {
            let inner = text::retained_within(original_text, revised_text, budget)
                .map_err(|exhausted| diagnostics.budget(exhausted, limits))?;
            retained.extend(inner.into_iter().map(|span| text::Hunk {
                original: span.original.start + hunk.original.start
                    ..span.original.end + hunk.original.start,
                revised: span.revised.start + hunk.revised.start
                    ..span.revised.end + hunk.revised.start,
            }));
        }
    }
    pair.hunks = diff.hunks;
    pair.formatting = text::formatting(&o.source, &r.source, &retained);
    if !inputs.compose
        && let Some(span) = pair.formatting.first()
    {
        diagnostics.needs_composer = inputs.same_frame;
        let (i, j) = (span.original.start, span.revised.start);
        diagnostics.block(
            CompareDiagnosticCode::FormattingChange,
            "formatting changed on text both documents share",
            vec![
                original.span(&o.path, i..i + 1),
                revised.span(&r.path, j..j + 1),
            ],
        )?;
        return Ok(None);
    }
    pair.formatting.sort_by_key(|span| span.original.start);
    Ok(Some(pair))
}

fn check_structure(inputs: &Inputs<'_>, diagnostics: &mut Diagnostics) -> Result<bool, Stop> {
    let (a, b) = (inputs.original_body, inputs.revised_body);
    if !inputs.same_frame && (inputs.compose || a.blocks == b.blocks) {
        diagnostics.block(
            CompareDiagnosticCode::StructureChange,
            "the main document part differs around its body blocks, for example in wrappers, body-level markers or final section properties",
            vec![
                location(CompareInput::Original, Some(&inputs.original.document_part), None),
                location(CompareInput::Revised, Some(&inputs.revised.document_part), None),
            ],
        )?;
    }
    let same_shape = a.others.len() == b.others.len()
        && a.others
            .iter()
            .zip(&b.others)
            .all(|(x, y)| x.local == y.local);
    if !same_shape {
        let describe = |others: &[OtherBlock]| {
            others
                .iter()
                .map(OtherBlock::label)
                .collect::<Vec<_>>()
                .join(", ")
        };
        let code = if a
            .others
            .iter()
            .chain(&b.others)
            .any(|other| other.local == "tbl")
        {
            CompareDiagnosticCode::TableChange
        } else {
            CompareDiagnosticCode::StructureChange
        };
        diagnostics.block(
            code,
            format!(
                "the body's tables and other blocks differ: [{}] against [{}]",
                describe(&a.others),
                describe(&b.others)
            ),
            a.others
                .iter()
                .map(|other| inputs.original.at(&other.path))
                .chain(b.others.iter().map(|other| inputs.revised.at(&other.path)))
                .collect(),
        )?;
        return Ok(false);
    }
    for (x, y) in a.others.iter().zip(&b.others) {
        if x.canonical != y.canonical {
            diagnostics.block(
                x.code(),
                format!(
                    "a {} changed; only body paragraph text is compared",
                    x.label()
                ),
                vec![inputs.original.at(&x.path), inputs.revised.at(&y.path)],
            )?;
        }
    }
    Ok(true)
}

fn report_issues(
    inputs: &Inputs<'_>,
    (segment_a, segment_b): (&[usize], &[usize]),
    issues: Vec<Issue>,
    diagnostics: &mut Diagnostics,
) -> Result<(), Stop> {
    let at_a = |index: usize| {
        inputs
            .original
            .at(&inputs.original_body.paragraphs[segment_a[index]].path)
    };
    let at_b = |index: usize| {
        inputs
            .revised
            .at(&inputs.revised_body.paragraphs[segment_b[index]].path)
    };
    for issue in issues {
        diagnostics.needs_composer = inputs.same_frame;
        match issue {
            Issue::Moved { original, revised } => diagnostics.block(
                CompareDiagnosticCode::ParagraphMove,
                "a paragraph moved; moves are not recorded as tracked changes",
                vec![at_a(original), at_b(revised)],
            )?,
            Issue::Count { original, revised } => {
                let (code, message) = if revised.len() > original.len() {
                    (
                        CompareDiagnosticCode::ParagraphInsertion,
                        "whole paragraphs were added; only text within existing paragraphs is compared",
                    )
                } else {
                    (
                        CompareDiagnosticCode::ParagraphDeletion,
                        "whole paragraphs were removed; only text within existing paragraphs is compared",
                    )
                };
                diagnostics.block(
                    code,
                    message,
                    original.map(at_a).chain(revised.map(at_b)).collect(),
                )?;
            }
            Issue::Ambiguous { original, revised } => diagnostics.block(
                CompareDiagnosticCode::AmbiguousAlignment,
                "several paragraphs changed with no evidence of which replaced which",
                original.map(at_a).chain(revised.map(at_b)).collect(),
            )?,
        }
    }
    Ok(())
}

fn inspect_gap(
    inputs: &Inputs<'_>,
    removed: &[usize],
    added: &[usize],
    (original, revised): (usize, usize),
    trailing: bool,
    pairs: &mut Vec<PairDiff>,
    diagnostics: &mut Diagnostics,
) -> Result<(), Stop> {
    for (whole, gap, package, body) in [
        (
            Whole::Deletion,
            removed,
            inputs.original,
            inputs.original_body,
        ),
        (Whole::Insertion, added, inputs.revised, inputs.revised_body),
    ] {
        let offset = match whole {
            Whole::Deletion if trailing => {
                inputs.revised_body.paragraphs[revised].source.units.len()
            }
            Whole::Insertion if trailing => {
                inputs.original_body.paragraphs[original].source.units.len()
            }
            _ => 0,
        } as u32;
        for &index in gap {
            let paragraph = &body.paragraphs[index];
            if !paragraph.can_track_whole(whole) {
                let (code, message) = match paragraph.source.edit_blocker() {
                    Some(blocker) => (blocker.code, blocker.message.as_str()),
                    None if paragraph.source.section => (
                        CompareDiagnosticCode::FormattingChange,
                        "the paragraph contains section properties",
                    ),
                    None => (
                        CompareDiagnosticCode::UnsupportedContent,
                        "the paragraph contains unsupported content",
                    ),
                };
                diagnostics.block(
                    code,
                    format!("a changed paragraph cannot be edited: {message}"),
                    vec![package.at(&paragraph.path)],
                )?;
                continue;
            }
            let end = paragraph.source.units.len() as u32;
            let (left, right, old, new) = match whole {
                Whole::Deletion => (index, revised, 0..end, offset..offset),
                Whole::Insertion => (original, index, offset..offset, 0..end),
            };
            pairs.push(PairDiff {
                original: left,
                revised: right,
                whole: Some(whole),
                mark: (!trailing || gap.last() != Some(&index)).then_some(whole),
                appended: trailing && whole == Whole::Insertion,
                hunks: vec![text::Hunk {
                    original: old,
                    revised: new,
                }],
                formatting: Vec::new(),
            });
        }
    }
    Ok(())
}

fn trailing_mark(
    inputs: &Inputs<'_>,
    a: &[usize],
    b: &[usize],
    (i, j): (usize, usize),
) -> Option<Whole> {
    let kind = match (i + 1 == a.len(), j + 1 == b.len()) {
        (true, false) => Whole::Insertion,
        (false, true) => Whole::Deletion,
        _ => return None,
    };
    let old = &inputs.original_body.paragraphs;
    let new = &inputs.revised_body.paragraphs;
    let left = &inputs.original_body.view.paragraphs[old[a[i]].session];
    let right = &inputs.revised_body.view.paragraphs[new[b[j]].session];
    let joined = if kind == Whole::Insertion {
        left
    } else {
        right
    };
    // Removing a mark keeps the run attributes seeded under the preceding paragraph's style.
    if !joined.text.is_empty()
        && left.style_id != right.style_id
        && (old[a[i]].formats != new[b[j]].formats
            || !old[a[i]].source.same_runs(&new[b[j]].source))
        && inputs.styles.effective(left.style_id.as_deref(), None)
            != inputs.styles.effective(right.style_id.as_deref(), None)
    {
        return None;
    }
    (old[*a.last()?].source.ppr == new[*b.last()?].source.ppr
        && a[i..]
            .iter()
            .all(|&k| old[k].can_track_whole(Whole::Deletion))
        && b[j..]
            .iter()
            .all(|&k| new[k].can_track_whole(Whole::Insertion)))
    .then_some(kind)
}

fn inspect_bodies(
    inputs: &Inputs<'_>,
    diagnostics: &mut Diagnostics,
) -> Result<Vec<PairDiff>, Stop> {
    let limits = &inputs.options.limits;
    let (a, b) = (inputs.original_body, inputs.revised_body);
    let mut seen = HashMap::new();
    let repeated: Vec<CompareLocation> = a
        .paragraphs
        .iter()
        .filter_map(|paragraph| {
            let id = paragraph.source.para_id.as_deref()?;
            (*seen.entry(id).and_modify(|count| *count += 1).or_insert(1) == 2)
                .then(|| inputs.original.at(&paragraph.path))
        })
        .collect();
    if !repeated.is_empty() {
        diagnostics.push(
            CompareDiagnosticCode::AmbiguousIdentity,
            Severity::Warning,
            "paragraph ids repeat in the original; changes are addressed by position instead"
                .to_owned(),
            repeated,
        )?;
    }
    let mut pairs = Vec::new();
    if !check_structure(inputs, diagnostics)? {
        return Ok(pairs);
    }
    let mut budget = Budget {
        alignment_cells: limits.max_alignment_cells,
        diff_cells: limits.max_diff_cells,
    };
    for (segment_a, segment_b) in a.segments.iter().zip(&b.segments) {
        let texts_a: Vec<&str> = segment_a
            .iter()
            .map(|i| a.paragraphs[*i].text.as_str())
            .collect();
        let texts_b: Vec<&str> = segment_b
            .iter()
            .map(|j| b.paragraphs[*j].text.as_str())
            .collect();
        let mut alignment =
            align::align(&texts_a, &texts_b, &mut budget, inputs.compose).map_err(|exhausted| {
                diagnostics.needs_composer |= inputs.same_frame && exhausted == Exhausted::Gap;
                diagnostics.budget(exhausted, limits)
            })?;
        let mut trailing = None;
        if !inputs.compose || segment_a.is_empty() || segment_b.is_empty() {
            report_issues(
                inputs,
                (segment_a, segment_b),
                alignment.issues,
                diagnostics,
            )?;
        } else {
            let last = (segment_a.len() - 1, segment_b.len() - 1);
            if let Some(&end) = alignment.pairs.last() {
                trailing = trailing_mark(inputs, segment_a, segment_b, end);
            }
            if trailing.is_none() {
                alignment.pairs.retain(|&(i, j)| i < last.0 && j < last.1);
            }
            alignment.pairs.push(last);
        }
        let (mut next_a, mut next_b) = (0, 0);
        for (i, j) in alignment.pairs {
            let (original, revised) = (segment_a[i], segment_b[j]);
            let last = i + 1 == segment_a.len() || j + 1 == segment_b.len();
            let mark = if last { trailing.take() } else { None };
            let Some(pair) = inspect_pair(
                inputs,
                (original, revised),
                last && mark.is_none(),
                mark,
                &mut budget,
                diagnostics,
            )?
            else {
                continue;
            };
            if inputs.compose {
                inspect_gap(
                    inputs,
                    &segment_a[next_a..i],
                    &segment_b[next_b..j],
                    (original, revised),
                    false,
                    &mut pairs,
                    diagnostics,
                )?;
                (next_a, next_b) = (i + 1, j + 1);
            }
            if mark.is_some() {
                pairs.push(pair);
                inspect_gap(
                    inputs,
                    &segment_a[next_a..],
                    &segment_b[next_b..],
                    (original, revised),
                    true,
                    &mut pairs,
                    diagnostics,
                )?;
                break;
            }
            if !pair.hunks.is_empty() || !pair.formatting.is_empty() {
                pairs.push(pair);
            }
        }
    }
    Ok(pairs)
}

/// Reads and seeds both inputs and inspects every difference between them. `doc` receives the
/// original and `revised_doc` the revised package.
fn inspect_comparison(
    (doc, original_bytes): (&EditingDoc, &[u8]),
    (revised_doc, revised_bytes): (&EditingDoc, &[u8]),
    options: &ResolvedOptions,
    native_save: bool,
    diagnostics: &mut Diagnostics,
) -> Result<ComparisonInspection, Stop> {
    let limits = &options.limits;
    let original = Package::read(CompareInput::Original, original_bytes, limits, diagnostics)?;
    let revised = Package::read(CompareInput::Revised, revised_bytes, limits, diagnostics)?;
    let mut budget = InspectionBudget {
        paragraphs: 0,
        max_paragraphs: limits.max_paragraphs,
        text_units: limits.max_text_units,
    };
    let mut shows_properties = package::scan(&original, &mut budget, diagnostics)?;
    shows_properties |= package::scan(&revised, &mut budget, diagnostics)?;
    let existing_revisions = diagnostics.blocked;
    let mut fonts = package::compare_parts(&original, &revised, shows_properties, diagnostics)?;
    if existing_revisions {
        return Err(Stop);
    }
    let styles = match RunStyles::read(&original.parts) {
        Ok(styles) => styles,
        Err(message) => {
            diagnostics.block(
                CompareDiagnosticCode::InvalidDocx,
                format!("the original document's styles cannot be read: {message}"),
                vec![location(CompareInput::Original, None, None)],
            )?;
            return Err(Stop);
        }
    };
    seed(doc, &original, original_bytes, diagnostics)?;
    seed(revised_doc, &revised, revised_bytes, diagnostics)?;
    let compose = native_save || fonts.as_ref().is_some_and(fonts::Plan::has_additions);
    let original_body = read_body(&original, doc, &styles, compose, diagnostics)?;
    let revised_body = read_body(&revised, revised_doc, &styles, compose, diagnostics)?;
    let pairs = inspect_bodies(
        &Inputs {
            original: &original,
            revised: &revised,
            original_body: &original_body,
            revised_body: &revised_body,
            styles: &styles,
            options,
            compose,
            same_frame: original_body.same_frame(&revised_body),
        },
        diagnostics,
    )?;
    if let Some(plan) = &fonts {
        let path = &plan.path;
        let merge = plan.has_additions() && !pairs.is_empty();
        if merge && !native_save && !diagnostics.blocked {
            diagnostics.needs_composer = true;
            diagnostics.block(
                CompareDiagnosticCode::FormattingChange,
                format!("{path} differs: {}", package::FORMATTING_DIFFERENCE),
                vec![
                    location(CompareInput::Original, Some(path), None),
                    location(CompareInput::Revised, Some(path), None),
                ],
            )?;
            return Err(Stop);
        }
        let message = if merge {
            "lists other fonts; the redline lists the fonts of both files"
        } else {
            "differs; the original's list is kept"
        };
        diagnostics.push(
            CompareDiagnosticCode::MetadataDifference,
            Severity::Info,
            format!("{path} {message}"),
            vec![location(CompareInput::Revised, Some(path), None)],
        )?;
        if !merge {
            fonts = None;
        }
    }
    Ok(ComparisonInspection {
        original,
        revised,
        fonts,
        original_body,
        revised_body,
        pairs,
    })
}

/// The changes, the batch steps that author them, and what the saved result must show.
pub(crate) struct ComparePlan {
    changes: Vec<ComparedChange>,
    steps: Vec<RichReplacement>,
    paragraphs: Vec<verify::ChangedParagraph>,
}

/// Plans one rich tracked replacement per differing stretch, in document order.
fn plan_comparison(
    inspection: &ComparisonInspection,
    revised_doc: &EditingDoc,
    options: &ResolvedOptions,
) -> ComparePlan {
    let (original, revised) = (&inspection.original, &inspection.revised);
    let suggest = EditSuggestion {
        author: options.author.clone(),
        date: options.date.clone(),
    };
    let mut plan = ComparePlan {
        changes: Vec::new(),
        steps: Vec::new(),
        paragraphs: Vec::new(),
    };
    for pair in &inspection.pairs {
        let o = &inspection.original_body.paragraphs[pair.original];
        let r = &inspection.revised_body.paragraphs[pair.revised];
        let deletion = pair.whole == Some(Whole::Deletion);
        let insertion = pair.whole == Some(Whole::Insertion);
        let revised_attrs = if deletion {
            Vec::new()
        } else {
            text::unit_attrs(
                revised_doc,
                BODY,
                &inspection.revised_body.view.paragraphs[r.session],
            )
        };
        let first = plan.changes.len();
        for hunk in &pair.hunks {
            let span =
                |package: &Package, paragraph: &BodyParagraph, range: std::ops::Range<u32>| {
                    CompareTextSpan {
                        part: package.document_part.clone(),
                        part_sha256: package.document_sha256.clone(),
                        path: paragraph.path.clone(),
                        start: range.start,
                        end: range.end,
                        text: if range.is_empty() {
                            String::new()
                        } else {
                            text::slice(&paragraph.text, range).to_owned()
                        },
                    }
                };
            let kind = match (
                hunk.original.is_empty() && !deletion,
                hunk.revised.is_empty(),
            ) {
                (true, _) => ChangeKind::Insertion,
                (_, true) => ChangeKind::Deletion,
                _ => ChangeKind::Replacement,
            };
            let original_span = span(original, o, hunk.original.clone());
            if pair.whole.is_none() {
                plan.steps.push(RichReplacement {
                    story: BODY.to_owned(),
                    paragraph: o.session,
                    start: hunk.original.start,
                    end: hunk.original.end,
                    expect: EditGuard {
                        text: original_span.text.clone(),
                    },
                    runs: text::rich_runs(&r.text, hunk.revised.clone(), &revised_attrs),
                    suggest: suggest.clone(),
                });
            }
            plan.changes.push(ComparedChange {
                id: format!("change-{}", plan.changes.len()),
                kind,
                original: original_span,
                revised: span(revised, r, hunk.revised.clone()),
            });
        }
        plan.paragraphs.push(verify::ChangedParagraph {
            session: o.session,
            block: o.block,
            path: o.path.clone(),
            whole: pair.whole,
            mark: pair.mark,
            appended: pair.appended,
            mark_id: None,
            revised_text: if deletion {
                String::new()
            } else {
                r.text.clone()
            },
            revised_atoms: if deletion {
                Vec::new()
            } else {
                r.atoms.clone()
            },
            revised_attrs: revised_attrs.iter().map(verify::comparable).collect(),
            original_formats: if insertion {
                Vec::new()
            } else {
                o.formats.clone().unwrap_or_default()
            },
            revised_formats: if deletion {
                Vec::new()
            } else {
                r.formats.clone().unwrap_or_default()
            },
            changes: first..plan.changes.len(),
            hunks: pair.hunks.clone(),
            format_ids: Vec::new(),
        });
    }
    plan
}

/// The largest numeric `w:id` the main document part already uses.
fn highest_annotation_id(package: &Package) -> u32 {
    package
        .part(&package.document_part)
        .and_then(|bytes| package::parse(bytes, &package.document_part))
        .and_then(|document| {
            let root = document.root()?;
            Some(xml::highest_id(root, &mut Namespaces::default()))
        })
        .unwrap_or(0)
}

/// The save clock: the revision date at millisecond precision.
fn save_clock(date: &str) -> String {
    let (seconds, fraction) = date
        .trim_end_matches('Z')
        .split_once('.')
        .unwrap_or((date.trim_end_matches('Z'), ""));
    format!("{seconds}.{:0<3.3}Z", fraction)
}

fn seed(
    doc: &EditingDoc,
    package: &Package,
    bytes: &[u8],
    diagnostics: &mut Diagnostics,
) -> Result<(), Stop> {
    let seeded = crate::seed::parse_docx_with_parts(bytes).and_then(|(envelope, parts)| {
        crate::seed::seed_parsed_docx_with(doc, envelope, Some(&parts))
    });
    if let Err(message) = seeded {
        diagnostics.block(
            CompareDiagnosticCode::InvalidDocx,
            format!("the document could not be read: {message}"),
            vec![location(package.input, None, None)],
        )?;
        return Err(Stop);
    }
    Ok(())
}

/// Applied changes awaiting their saved bytes: what the save needs and the saved result must
/// satisfy.
pub(crate) struct CompareApplied {
    changes: Vec<ComparedChange>,
    diagnostics: Diagnostics,
    manifest: SaveManifest,
    postconditions: ComparePostconditions,
}

impl CompareApplied {
    /// The final result for `bytes`, the saved comparison: verified against both inputs.
    pub(crate) fn finish(
        mut self,
        bytes: &[u8],
        limits: &CompareLimits,
    ) -> Result<Settled, serde_json::Error> {
        if let Err(found) = verify::verify_saved_comparison(bytes, &self.postconditions, limits) {
            for diagnostic in found {
                if self
                    .diagnostics
                    .push(
                        diagnostic.code,
                        diagnostic.severity,
                        diagnostic.message,
                        diagnostic.locations,
                    )
                    .is_err()
                {
                    break;
                }
            }
        }
        Settled::new(
            !self.diagnostics.blocked,
            false,
            self.changes,
            self.diagnostics.items,
            limits.max_result_bytes,
        )
    }

    /// The final result when the save projection failed with `message`.
    pub(crate) fn fail(
        mut self,
        message: &str,
        limits: &CompareLimits,
    ) -> Result<Settled, serde_json::Error> {
        let _ = self.diagnostics.block(
            CompareDiagnosticCode::SerializationFailed,
            format!("the compared document could not be saved: {message}"),
            Vec::new(),
        );
        self.diagnostics.blocked = true;
        Settled::new(
            false,
            false,
            Vec::new(),
            self.diagnostics.items,
            limits.max_result_bytes,
        )
    }
}

/// Applies `plan` to `doc` as one batch outside undo history and maps each revision the batch
/// recorded to the serialized ids of its deletion and insertion. `Ok(Err)` is a refusal already
/// recorded in `diagnostics`; `Err` is an internal failure.
fn apply_comparison(
    doc: &EditingDoc,
    undo: &UndoSession,
    plan: ComparePlan,
    original: (&Package, &[u8]),
    options: &ResolvedOptions,
    diagnostics: &mut Diagnostics,
) -> EditResult<Result<(Vec<ComparedChange>, SaveManifest, ComparePostconditions), Stop>> {
    let (package, original_bytes) = original;
    let needed = plan
        .changes
        .iter()
        .map(|change| {
            u64::from(!change.original.text.is_empty()) + u64::from(!change.revised.text.is_empty())
        })
        .sum::<u64>();
    let first_id = highest_annotation_id(package);
    if u64::from(first_id) + needed > i32::MAX as u64 {
        return Ok(Err(diagnostics.exhausted(
            "the original's annotation ids leave no room for the revisions".to_owned(),
        )));
    }
    let steps: Vec<BatchStep<'_>> = plan.steps.iter().map(BatchStep::Rich).collect();
    let application = match doc.apply_steps(
        &doc.version(),
        EditSource::Host,
        EditHistory::None,
        &steps,
        undo,
        options.limits.max_staged_bytes,
    )? {
        Ok(application) => application,
        Err(refusal) => {
            let code = serde_json::to_value(refusal.failure.code)
                .ok()
                .and_then(|code| code.as_str().map(str::to_owned))
                .unwrap_or_default();
            let locations = refusal
                .failure
                .step_index
                .and_then(|index| plan.changes.get(index as usize))
                .map(|change| {
                    vec![package.span(
                        &change.original.path,
                        change.original.start..change.original.end,
                    )]
                })
                .unwrap_or_default();
            let _ = diagnostics.block(
                CompareDiagnosticCode::BatchRefused,
                format!(
                    "the planned changes could not be applied ({code}): {}",
                    refusal.failure.message
                ),
                locations,
            );
            return Ok(Err(Stop));
        }
    };
    let mut next = first_id;
    let mut allocate = || {
        next += 1;
        next
    };
    let mut revision_ids: BTreeMap<String, RevisionNumbers> = BTreeMap::new();
    let mut change_ids = Vec::with_capacity(plan.changes.len());
    for (change, receipt) in plan.changes.iter().zip(&application.receipts) {
        let [session_id] = receipt.revision_ids.as_slice() else {
            return Err(EditError::InvalidUpdate(format!(
                "{} recorded {} revisions instead of one",
                change.id,
                receipt.revision_ids.len()
            )));
        };
        if revision_ids.contains_key(session_id) {
            return Err(EditError::InvalidUpdate(format!(
                "{} shares a revision with another change",
                change.id
            )));
        }
        let mut numbers = RevisionNumbers::default();
        if !change.original.text.is_empty() {
            numbers.deletion = Some(allocate());
        }
        if !change.revised.text.is_empty() {
            numbers.insertion = Some(allocate());
        }
        revision_ids.insert(session_id.clone(), numbers);
        change_ids.push(numbers);
    }
    let manifest = SaveManifest {
        part_sha256: package.document_sha256.clone(),
        paragraphs: plan
            .paragraphs
            .iter()
            .map(|paragraph| SourceParagraphTarget {
                path: paragraph.path.clone(),
                block: paragraph.block,
            })
            .collect(),
        revision_ids,
        seed: sha256(original_bytes),
        now: save_clock(&options.date),
    };
    Ok(Ok((
        plan.changes,
        manifest,
        ComparePostconditions {
            original: original_bytes.to_vec(),
            revised: None,
            fonts: None,
            document_part: package.document_part.clone(),
            author: options.author.clone(),
            date: options.date.clone(),
            paragraphs: plan.paragraphs,
            change_ids,
        },
    )))
}

/// Compares `original` with `revised` and applies the differences to `doc`, which must not hold
/// a document yet and is seeded from `original`. `undo` is `doc`'s history; the comparison stays
/// out of it. `Err` is an internal failure.
pub(crate) fn compare_into(
    doc: &EditingDoc,
    undo: &UndoSession,
    original_bytes: &[u8],
    revised_bytes: &[u8],
    options: &ResolvedOptions,
) -> EditResult<CompareOutcome> {
    let empty = {
        let txn = doc.yrs_doc().transact();
        txn.get_map(crate::STORIES)
            .is_none_or(|stories| crate::live_stories(&stories, &txn).next().is_none())
    };
    if !empty {
        return Err(EditError::InvalidUpdate(
            "a comparison needs a session that holds no document".to_owned(),
        ));
    }
    let compare =
        || compare_into_with_save_seed(doc, undo, original_bytes, revised_bytes, options, false);
    #[cfg(not(target_arch = "wasm32"))]
    {
        if let Some(diagnostics) = input_size_refusal(original_bytes, revised_bytes, options) {
            return Ok(CompareOutcome::Refused(diagnostics));
        }
        docx_parse::nesting::with_nesting_stack(docx_parse::nesting::MAX_NESTING_CEILING, compare)
    }
    #[cfg(target_arch = "wasm32")]
    compare()
}

fn compare_into_with_save_seed(
    doc: &EditingDoc,
    undo: &UndoSession,
    original_bytes: &[u8],
    revised_bytes: &[u8],
    options: &ResolvedOptions,
    native_save: bool,
) -> EditResult<CompareOutcome> {
    let limits = &options.limits;
    let mut diagnostics = Diagnostics::new(limits.max_diagnostics, options.unsupported);
    let revised_doc = EditingDoc::new(REVISED_CLIENT_ID);
    let inspection = inspect_comparison(
        (doc, original_bytes),
        (&revised_doc, revised_bytes),
        options,
        native_save,
        &mut diagnostics,
    );
    let inspection = match inspection {
        Ok(inspection) if !diagnostics.blocked => inspection,
        _ => return Ok(CompareOutcome::Refused(diagnostics)),
    };
    let formatting: usize = inspection.pairs.iter().map(|p| p.formatting.len()).sum();
    let whole = inspection.pairs.iter().any(|pair| pair.whole.is_some());
    if formatting > 0 || whole || inspection.fonts.is_some() {
        let count = formatting
            + inspection
                .pairs
                .iter()
                .map(|p| p.hunks.len())
                .sum::<usize>();
        if count > limits.max_changes {
            let _ = diagnostics.exhausted(format!(
                "the comparison has {count} changes, more than maxChanges ({})",
                limits.max_changes
            ));
            return Ok(CompareOutcome::Refused(diagnostics));
        }
        if doc.encode_state_as_update_v1().len() > limits.max_staged_bytes
            || (whole && revised_doc.encode_state_as_update_v1().len() > limits.max_staged_bytes)
        {
            let _ = diagnostics.block(
                CompareDiagnosticCode::BatchRefused,
                format!(
                    "the planned changes could not be applied (limit-exceeded): batches stage documents of at most {} bytes",
                    limits.max_staged_bytes
                ),
                Vec::new(),
            );
            return Ok(CompareOutcome::Refused(diagnostics));
        }
        let plan = plan_comparison(&inspection, &revised_doc, options);
        return compose::compare(
            inspection,
            original_bytes,
            whole.then_some(revised_bytes),
            options,
            plan,
            diagnostics,
        );
    }
    for pair in &inspection.pairs {
        for (doc, body, index, original) in [
            (doc, &inspection.original_body, pair.original, true),
            (&revised_doc, &inspection.revised_body, pair.revised, false),
        ] {
            let paragraph = &body.paragraphs[index];
            let view = &body.view.paragraphs[paragraph.session];
            let changes = pair.hunks.iter().map(|hunk| {
                if original {
                    hunk.original.clone()
                } else {
                    hunk.revised.clone()
                }
            });
            text::state_complex_script(
                doc,
                BODY,
                view,
                &paragraph.complex_script,
                native_save,
                changes,
            );
        }
    }
    let plan = plan_comparison(&inspection, &revised_doc, options);
    if plan.changes.len() > limits.max_changes {
        let _ = diagnostics.exhausted(format!(
            "the comparison has {} changes, more than maxChanges ({})",
            plan.changes.len(),
            limits.max_changes
        ));
        return Ok(CompareOutcome::Refused(diagnostics));
    }
    if plan.steps.is_empty() {
        if original_bytes.len() > limits.max_output_bytes {
            let _ = diagnostics.exhausted(format!(
                "the unchanged document has {} bytes, more than maxOutputBytes ({})",
                original_bytes.len(),
                limits.max_output_bytes
            ));
            return Ok(CompareOutcome::Refused(diagnostics));
        }
        return Ok(CompareOutcome::Unchanged(diagnostics));
    }
    if native_save {
        doc.retain_source_docx(original_bytes);
        doc.capture_comparison_save_seed();
    }
    match apply_comparison(
        doc,
        undo,
        plan,
        (&inspection.original, original_bytes),
        options,
        &mut diagnostics,
    )? {
        Ok((changes, manifest, postconditions)) => {
            Ok(CompareOutcome::Applied(Box::new(CompareApplied {
                changes,
                diagnostics,
                manifest,
                postconditions,
            })))
        }
        Err(Stop) => Ok(CompareOutcome::Refused(diagnostics)),
    }
}

/// Parses bridge options: `Ok(Err(diagnostic))` when they are well-formed but unusable.
pub(crate) fn parse_options(
    json: &str,
) -> Result<Result<ResolvedOptions, CompareDiagnostic>, serde_json::Error> {
    let wire: CompareOptionsWire = serde_json::from_str(json)?;
    Ok(ResolvedOptions::resolve(wire).map_err(invalid_options))
}

fn invalid_options(message: String) -> CompareDiagnostic {
    CompareDiagnostic {
        code: CompareDiagnosticCode::InvalidOptions,
        severity: Severity::Error,
        message,
        locations: Vec::new(),
    }
}

/// The refusal for unusable options.
fn refused(diagnostic: CompareDiagnostic) -> Result<Settled, serde_json::Error> {
    Settled::new(
        false,
        false,
        Vec::new(),
        vec![diagnostic],
        options::CEILINGS.max_result_bytes,
    )
}

/// The refusal JSON for unusable options.
pub(crate) fn refused_json(diagnostic: CompareDiagnostic) -> Result<String, serde_json::Error> {
    refused(diagnostic).map(|settled| settled.json)
}

/// Saves the applied comparison in `doc` with the native session save: only the compared
/// paragraphs are written, with the comparison's revision ids, seed and clock.
fn save_applied(
    doc: &EditingDoc,
    applied: &CompareApplied,
    limits: &CompareLimits,
) -> Result<Vec<u8>, SessionSaveError> {
    let manifest = &applied.manifest;
    let options = SessionSaveOptions {
        now: manifest.now.clone(),
        seed: Some(manifest.seed.clone()),
        revision_ids: manifest.revision_ids.clone(),
        source_paragraphs: Some(S13SourceParagraphs {
            part_sha256: manifest.part_sha256.clone(),
            paragraphs: manifest
                .paragraphs
                .iter()
                .map(|paragraph| S13SourceParagraph {
                    path: paragraph.path.clone(),
                    block: paragraph.block,
                })
                .collect(),
        }),
        ..SessionSaveOptions::default()
    };
    let Some(prepared) = doc.save_docx_request_with_body_check(&options)? else {
        return Err(SessionSaveError::Write(
            "the comparison has no save request".to_owned(),
        ));
    };
    let source = &applied.postconditions.original;
    let parts = ooxml_opc::unzip_parts_with_limits(source, limits.max_expanded_bytes as u64)
        .map_err(SessionSaveError::Write)?;
    let (bytes, report) = write_docx_s13_parts_with_report(prepared.request, &parts, Some(source))
        .map_err(|error| SessionSaveError::Write(error.to_string()))?;
    if let Some(body) = prepared.spliced_body
        && let Ok(archive) = verify::checked_output_archive(&bytes, limits)
    {
        let before = parts
            .iter()
            .find(|(part, _)| part == &body.part)
            .map(|(_, xml)| xml.as_slice());
        let saved = archive
            .parts()
            .position(|(part, _)| part == body.part.as_str())
            .map(|position| archive.read(position))
            .transpose()
            .map_err(SessionSaveError::Write)?;
        body.verify(before.zip(saved.as_deref()), &report)?;
    }
    Ok(bytes)
}

/// The result of [`compare_docx`]: a redline, or a refusal as data.
#[derive(Clone, Debug, Eq, PartialEq)]
pub enum CompareResult {
    /// The original with the differences as tracked changes; with none, the original bytes.
    Compared {
        docx: Vec<u8>,
        /// Text edits and whole paragraphs. Run formatting appears in diagnostics.
        changes: Vec<ComparedChange>,
        diagnostics: Vec<CompareDiagnostic>,
    },
    /// Blocking diagnostics; no document is returned.
    Refused { diagnostics: Vec<CompareDiagnostic> },
}

/// Tracks body paragraphs, text and run formatting changes by `options.author` at `options.date`.
/// Unsupported differences and unusable options return diagnostics. `Err` is an internal failure.
pub fn compare_docx(
    original: &[u8],
    revised: &[u8],
    options: &CompareOptions,
) -> EditResult<CompareResult> {
    let options = CompareOptionsWire::try_from(options)
        .and_then(ResolvedOptions::resolve)
        .map_err(invalid_options);
    let (settled, saved) = settle_comparison(original, revised, options)?;
    Ok(settled.into_result(original, saved))
}

/// [`compare_docx`] with bridge JSON options, returning the final result as bridge JSON and the
/// saved redline of an `ok` result. Malformed options are an `Err`.
// Used by the native compare parity test; not part of the stable API.
#[doc(hidden)]
pub fn compare_docx_json(
    original: &[u8],
    revised: &[u8],
    options: &str,
) -> EditResult<(String, Option<Vec<u8>>)> {
    let options = parse_options(options).map_err(internal)?;
    let (settled, saved) = settle_comparison(original, revised, options)?;
    Ok((settled.json, saved))
}

fn internal(error: serde_json::Error) -> EditError {
    EditError::InvalidUpdate(error.to_string())
}

fn input_size_error(name: &str, len: usize, limit: usize) -> Option<String> {
    (len > limit)
        .then(|| format!("the {name} document has {len} bytes, more than maxInputBytes ({limit})"))
}

#[cfg(not(target_arch = "wasm32"))]
fn input_size_refusal(
    original: &[u8],
    revised: &[u8],
    options: &ResolvedOptions,
) -> Option<Diagnostics> {
    let limit = options.limits.max_input_bytes;
    let message = input_size_error("original", original.len(), limit)
        .or_else(|| input_size_error("revised", revised.len(), limit))?;
    let mut diagnostics = Diagnostics::new(options.limits.max_diagnostics, options.unsupported);
    let _ = diagnostics.exhausted(message);
    Some(diagnostics)
}

/// Runs a comparison in a private session and saves any redline with the native session save.
fn settle_comparison(
    original: &[u8],
    revised: &[u8],
    options: Result<ResolvedOptions, CompareDiagnostic>,
) -> EditResult<(Settled, Option<Vec<u8>>)> {
    let options = match options {
        Ok(options) => options,
        Err(diagnostic) => return Ok((refused(diagnostic).map_err(internal)?, None)),
    };
    #[cfg(not(target_arch = "wasm32"))]
    if let Some(diagnostics) = input_size_refusal(original, revised, &options) {
        return Ok((
            Settled::new(
                false,
                false,
                Vec::new(),
                diagnostics.items,
                options.limits.max_result_bytes,
            )
            .map_err(internal)?,
            None,
        ));
    }
    docx_parse::nesting::with_nesting_stack(docx_parse::nesting::MAX_NESTING_CEILING, || {
        settle_valid_comparison(original, revised, &options)
    })
}

fn settle_valid_comparison(
    original: &[u8],
    revised: &[u8],
    options: &ResolvedOptions,
) -> EditResult<(Settled, Option<Vec<u8>>)> {
    let doc = EditingDoc::new(COMPARE_CLIENT_ID);
    let limits = &options.limits;
    let outcome =
        compare_into_with_save_seed(&doc, &UndoSession::new(), original, revised, options, true)?;
    let settled = match outcome {
        CompareOutcome::Composed(result, bytes) => return Ok((result, bytes)),
        CompareOutcome::Refused(diagnostics) => Settled::new(
            false,
            false,
            Vec::new(),
            diagnostics.items,
            limits.max_result_bytes,
        ),
        CompareOutcome::Unchanged(diagnostics) => Settled::new(
            true,
            true,
            Vec::new(),
            diagnostics.items,
            limits.max_result_bytes,
        ),
        CompareOutcome::Applied(applied) => {
            return match save_applied(&doc, &applied, limits) {
                Ok(bytes) => {
                    let settled = applied.finish(&bytes, limits).map_err(internal)?;
                    let saved = settled.ok.then_some(bytes);
                    Ok((settled, saved))
                }
                Err(error) => Ok((
                    applied.fail(&error.to_string(), limits).map_err(internal)?,
                    None,
                )),
            };
        }
    };
    Ok((settled.map_err(internal)?, None))
}

#[cfg(test)]
mod tests;
