//! S13 package-save primitives.
//!
//! Selective document updates operate on exact UTF-8 spans. They never parse
//! and re-emit unchanged markup, so every byte outside an explicitly changed
//! paragraph remains authored exactly as it appeared in the source package.

use std::borrow::Cow;
use std::cell::{Cell, OnceCell, RefCell};
use std::collections::{BTreeMap, BTreeSet, HashMap, HashSet};
use std::sync::Arc;

use base64::Engine as _;
use indexmap::IndexMap;
use indexmap::map::Entry;
use serde::{Deserialize, Serialize};

use crate::block::BlockContent;
use crate::comments::Comment;
use crate::document::DocumentBody;
use crate::header_footer::HeaderFooter;
use crate::image::Image;
use crate::inline::{Hyperlink, InlineNode, Run, RunContent};
use crate::notes::Note;
use crate::numbering::NumberingDefinitions;
use crate::paragraph::{Paragraph, ParagraphContent};
use crate::paragraph_identity::parse_paragraph_id;
use crate::paragraph_patch::{ParagraphPatchError, PatchErrorCode};
use crate::relationships::{
    Relationship, TargetMode, relationship_part_path, relationship_types, resolve_relative_path,
};
use crate::table::{Table, TableCell};
use crate::vml::Watermark;
use crate::xml::{ParseBudget, ParseError, XmlElement, namespaces, parse_xml, strict_namespace};

use super::comment_references::{ParagraphLocation, normalize_comment_references};
use super::context::{S13SaveReport, SerializerContext};
use super::field_spans::FieldSpans;
use super::note_parts::{
    ENDNOTES, FOOTNOTES, NoteKind, settings_with_separators, styles_with_note_styles,
    with_separators,
};
use super::numbering::serialize_numbering_xml;
use super::paragraph::{Within, link_writes, serialize_paragraph, written_link_children};
use super::paragraph_ids::{
    COMMENTS_PART, S13ParagraphIds, S13SplicedPart, S13TouchedPart, S13WholePart,
    apply_assignments, comment_companions, model_paragraph_ids, patch_comment_parts, patch_part,
};
use super::part_links;
use super::parts::{
    document_root, serialize_comments_extended_part, serialize_comments_extensible_part,
    serialize_comments_ids_part, serialize_document_part, serialize_endnotes_part,
    serialize_footnotes_part, serialize_header_footer_over,
};
use super::raw::{math_subtree, validate_raw_subtree, validate_replayed_fragment};
use super::run::SVG_BLIP_EXTENSION_URI;
use super::s10::SerializerDeterminism;
use super::splice::{
    changes_comment_references, dropped_by_formatting, required_prefixes, root_bindings,
};
use super::watermark::{is_text, names_picture_of, text_watermark_of};
use super::xml_writer::escape_xml;
use crate::data_url::is_data_url;

const EMPTY_RELS_XML: &str = "<?xml version=\"1.0\" encoding=\"UTF-8\" standalone=\"yes\"?>\n<Relationships xmlns=\"http://schemas.openxmlformats.org/package/2006/relationships\"></Relationships>";
const HEADER_CONTENT_TYPE: &str =
    "application/vnd.openxmlformats-officedocument.wordprocessingml.header+xml";
const FOOTER_CONTENT_TYPE: &str =
    "application/vnd.openxmlformats-officedocument.wordprocessingml.footer+xml";
const NUMBERING_CONTENT_TYPE: &str =
    "application/vnd.openxmlformats-officedocument.wordprocessingml.numbering+xml";
const SETTINGS_CONTENT_TYPE: &str =
    "application/vnd.openxmlformats-officedocument.wordprocessingml.settings+xml";
const STYLES_CONTENT_TYPE: &str =
    "application/vnd.openxmlformats-officedocument.wordprocessingml.styles+xml";
const COMMENTS_CONTENT_TYPE: &str =
    "application/vnd.openxmlformats-officedocument.wordprocessingml.comments+xml";
const COMMENTS_EXTENDED_CONTENT_TYPE: &str =
    "application/vnd.openxmlformats-officedocument.wordprocessingml.commentsExtended+xml";
const COMMENTS_IDS_CONTENT_TYPE: &str =
    "application/vnd.openxmlformats-officedocument.wordprocessingml.commentsIds+xml";
const COMMENTS_EXTENSIBLE_CONTENT_TYPE: &str =
    "application/vnd.openxmlformats-officedocument.wordprocessingml.commentsExtensible+xml";

crate::json::pairs! { StoryList of StoryPair (String, HeaderFooter) }

#[derive(Clone, Debug, PartialEq, Serialize, Deserialize, hyperfly_core::typed::Typed)]
#[serde(rename_all = "camelCase", deny_unknown_fields)]
pub struct S13SaveOptions {
    #[serde(default = "default_true")]
    pub update_modified_date: bool,
    #[serde(default, skip_serializing_if = "Option::is_none")]
    pub modified_by: Option<String>,
}

impl Default for S13SaveOptions {
    fn default() -> Self {
        Self {
            update_modified_date: true,
            modified_by: None,
        }
    }
}

#[derive(Clone, Debug, PartialEq, Serialize, Deserialize, hyperfly_core::typed::Typed)]
#[serde(rename_all = "camelCase", deny_unknown_fields)]
pub struct S13SelectiveSave {
    #[serde(default)]
    pub changed_para_ids: Vec<String>,
    /// Body paragraphs addressed by source location. When present, only their spans of the main
    /// document part change and every other part keeps its source bytes; `changed_para_ids`
    /// must then be empty.
    #[serde(default, skip_serializing_if = "Option::is_none")]
    pub source_paragraphs: Option<S13SourceParagraphs>,
}

/// Main-document body paragraphs to replace, guarded by the digest of the part they address.
#[derive(Clone, Debug, PartialEq, Eq, Serialize, Deserialize, hyperfly_core::typed::Typed)]
#[serde(rename_all = "camelCase", deny_unknown_fields)]
pub struct S13SourceParagraphs {
    /// Lowercase hex SHA-256 of the source main document part.
    pub part_sha256: String,
    pub paragraphs: Vec<S13SourceParagraph>,
}

/// A `w:p` at `path` (element-child ordinals from the part's root element) whose content is
/// written from the model paragraph at body block `block`, which must be the story block at that
/// path. The source start tag and `w:pPr` are kept.
#[derive(Clone, Debug, PartialEq, Eq, Serialize, Deserialize, hyperfly_core::typed::Typed)]
#[serde(rename_all = "camelCase", deny_unknown_fields)]
pub struct S13SourceParagraph {
    pub path: Vec<u32>,
    pub block: usize,
}

#[derive(Clone, Debug, PartialEq, Serialize, Deserialize, hyperfly_core::typed::Typed)]
#[serde(rename_all = "camelCase", deny_unknown_fields)]
pub struct S13SaveRequest {
    pub determinism: SerializerDeterminism,
    pub document: DocumentBody,
    #[serde(default)]
    #[hyperfly(via = "StoryList")]
    pub header_entries: Vec<(String, HeaderFooter)>,
    #[serde(default)]
    #[hyperfly(via = "StoryList")]
    pub footer_entries: Vec<(String, HeaderFooter)>,
    #[serde(default)]
    pub footnotes: Vec<Note>,
    #[serde(default)]
    pub endnotes: Vec<Note>,
    #[serde(default)]
    pub footnote_separators: Vec<Note>,
    #[serde(default)]
    pub endnote_separators: Vec<Note>,
    #[serde(default)]
    #[hyperfly(via = "crate::relationships::RelationshipList")]
    pub relationship_entries: Vec<(String, Relationship)>,
    #[serde(default, skip_serializing_if = "Option::is_none")]
    pub numbering: Option<NumberingDefinitions>,
    #[serde(default)]
    pub options: S13SaveOptions,
    #[serde(default, skip_serializing_if = "Option::is_none")]
    pub selective: Option<S13SelectiveSave>,
    #[serde(default, skip_serializing_if = "Option::is_none")]
    pub paragraph_ids: Option<S13ParagraphIds>,
}

#[derive(Deserialize, hyperfly_core::typed::Typed)]
#[serde(rename_all = "camelCase")]
pub(super) struct BodySourceOrdinals {
    part: String,
    package_sha256: String,
    ordinals: Vec<Option<u32>>,
}

/// What a save is written from; the editor sends the parts behind the request only where it has them.
pub(super) struct SaveWire(
    pub(super) S13SaveRequest,
    pub(super) Option<BodySourceOrdinals>,
    /// How the document was opened; see [`crate::xml::read_fields_in_changes`].
    pub(super) bool,
);

impl SaveWire {
    fn read(wire: &serde_json::Value) -> serde_json::Result<Self> {
        let wire = wire.as_array().filter(|wire| wire.len() <= 3);
        let Some((request, rest)) = wire.and_then(|wire| wire.split_first()) else {
            return Err(serde::de::Error::custom(
                "a save is a request, ordinals and a flag",
            ));
        };
        let ordinals = rest.first().filter(|ordinals| !ordinals.is_null());
        let fields = rest.get(1).map(crate::json::read_model_tree).transpose()?;
        Ok(Self(
            crate::json::read_model_tree(request)?,
            ordinals.map(crate::json::read_model_tree).transpose()?,
            fields.unwrap_or_default(),
        ))
    }
}

fn default_true() -> bool {
    true
}

/// Assemble a complete DOCX package and deflate it through the existing
/// `ooxml-opc` writer. Original entries seed the output in archive order;
/// only editor-owned parts are overwritten or appended.
pub fn write_docx_s13(
    request: S13SaveRequest,
    original_docx: &[u8],
) -> Result<Vec<u8>, ParseError> {
    write_docx_s13_with_warnings(request, original_docx).map(|(bytes, _)| bytes)
}

pub fn write_docx_s13_with_warnings(
    request: S13SaveRequest,
    original_docx: &[u8],
) -> Result<(Vec<u8>, Vec<String>), ParseError> {
    let original_parts = ooxml_opc::unzip_parts(original_docx).map_err(ParseError::Container)?;
    write_parts_with_report(
        request,
        &original_parts,
        Some(original_docx),
        WriteMode::default(),
    )
    .map(|(bytes, report)| (bytes, report.warnings))
}

/// [`write_docx_s13`] seeded from already-inflated parts. `source` is the
/// original container, when the caller still holds it, so unchanged members
/// re-emit verbatim instead of being re-deflated.
pub fn write_docx_s13_parts(
    request: S13SaveRequest,
    original_parts: &[(String, Vec<u8>)],
    source: Option<&[u8]>,
) -> Result<Vec<u8>, ParseError> {
    write_parts_with_report(request, original_parts, source, WriteMode::default())
        .map(|(bytes, _)| bytes)
}

/// [`write_docx_s13_parts`] returning the save's diagnostics beside its bytes, with what a save
/// without paragraph identities drops from the stories it writes.
pub fn write_docx_s13_parts_with_report(
    request: S13SaveRequest,
    original_parts: &[(String, Vec<u8>)],
    source: Option<&[u8]>,
) -> Result<(Vec<u8>, S13SaveReport), ParseError> {
    let mode = WriteMode {
        reports_unplanned: true,
        ..WriteMode::default()
    };
    write_parts_with_report(request, original_parts, source, mode)
}

/// Internal to this workspace's crates, with no stability promise.
/// Each splice's `changed` must name every paragraph edited in text or comment marks.
/// The model's paragraphs must carry their source ordinals.
/// Unlisted paragraphs keep their source comment marks or the save takes the ordinary path.
#[doc(hidden)]
pub fn write_docx_s13_parts_with_complete_changes(
    request: S13SaveRequest,
    original_parts: &[(String, Vec<u8>)],
    source: Option<&[u8]>,
) -> Result<(Vec<u8>, S13SaveReport), ParseError> {
    write_docx_s13_parts_with_used_patches(request, original_parts, source)
        .map(|(bytes, report, _)| (bytes, report))
}

type SaveWithPatches = (Vec<u8>, S13SaveReport, BTreeMap<String, BTreeSet<u32>>);

/// For betteroffice-agents, no promise.
#[doc(hidden)]
pub fn write_docx_s13_parts_with_used_patches(
    request: S13SaveRequest,
    original_parts: &[(String, Vec<u8>)],
    source: Option<&[u8]>,
) -> Result<SaveWithPatches, ParseError> {
    let mode = WriteMode {
        complete_changes: true,
        ..WriteMode::default()
    };
    write_parts_with_patches(request, original_parts, source, mode)
}

/// Internal to this workspace's crates, with no stability promise.
/// The write whose bytes an application is handed: as [`write_docx_s13_parts_with_used_patches`]
/// for `complete_changes`, else as [`write_docx_s13_parts_with_report`], and every content control
/// that holds text alone written as such a control is. The other writes keep what the request holds, for
/// a caller that compares them with their source.
#[doc(hidden)]
pub fn write_docx_s13_parts_to_hand_out(
    request: S13SaveRequest,
    original_parts: &[(String, Vec<u8>)],
    source: Option<&[u8]>,
    complete_changes: bool,
) -> Result<SaveWithPatches, ParseError> {
    let mode = WriteMode {
        complete_changes,
        reports_unplanned: !complete_changes,
        joins_text_controls: true,
        ..WriteMode::default()
    };
    write_parts_with_patches(request, original_parts, source, mode)
}

#[derive(Clone, Copy, Default)]
struct WriteMode {
    /// Each splice's `changed` names every paragraph edited in text or comment marks.
    complete_changes: bool,
    /// Report what a whole write without paragraph identities drops.
    reports_unplanned: bool,
    /// Write each content control that holds text alone as such a control is.
    joins_text_controls: bool,
    /// Tell the id each new picture got.
    tells_pictures: bool,
}

fn write_parts_with_report(
    request: S13SaveRequest,
    original_parts: &[(String, Vec<u8>)],
    source: Option<&[u8]>,
    mode: WriteMode,
) -> Result<(Vec<u8>, S13SaveReport), ParseError> {
    write_parts_with_patches(request, original_parts, source, mode)
        .map(|(bytes, report, _)| (bytes, report))
}

fn write_parts_with_patches(
    request: S13SaveRequest,
    original_parts: &[(String, Vec<u8>)],
    source: Option<&[u8]>,
    mode: WriteMode,
) -> Result<SaveWithPatches, ParseError> {
    let limits = save_limits();
    let depth = crate::nesting::scan_package(original_parts, true);
    crate::nesting::with_nesting_stack(depth, move || {
        write_parts(request, original_parts, source, limits, depth, None, mode)
    })
}

fn save_limits() -> crate::ParseLimits {
    crate::ParseLimits {
        max_nesting_depth: crate::nesting::MAX_NESTING_CEILING,
        ..crate::ParseLimits::default()
    }
}

pub(crate) fn write_json_with_report(
    request_json: &str,
    original_docx: &[u8],
) -> Result<(Vec<u8>, S13SaveReport), String> {
    write_with_report(original_docx, 0, |depth| {
        if request_json.trim_start().starts_with('[') {
            crate::json::reparse_scanned_model(request_json, depth).and_then(|wire| {
                SaveWire::read(&wire).map_err(|error| ParseError::Canonical(error.to_string()))
            })
        } else {
            crate::json::reparse_scanned_typed(request_json, depth)
                .map(|request| SaveWire(request, None, false))
        }
    })
}

/// [`write_json_with_report`] for a request that came as a message.
pub(crate) fn write_message_with_report(
    message: &[u8],
    original_docx: &[u8],
) -> Result<(Vec<u8>, S13SaveReport), String> {
    write_with_report(original_docx, crate::nesting::MAX_NESTING_DEPTH, |depth| {
        super::save_message::read(message, depth)
    })
}

/// `model_depth` is how deep the model may nest where the original does not.
fn write_with_report(
    original_docx: &[u8],
    model_depth: usize,
    read: impl FnOnce(usize) -> Result<SaveWire, ParseError>,
) -> Result<(Vec<u8>, S13SaveReport), String> {
    let original_parts = ooxml_opc::unzip_parts(original_docx)
        .map_err(|error| ParseError::Container(error).to_string())?;
    let limits = save_limits();
    let depth = crate::nesting::scan_package(&original_parts, true);
    crate::nesting::with_nesting_stack(depth.max(model_depth), || {
        let SaveWire(request, ordinals, fields) = read(depth).map_err(|error| match error {
            ParseError::Canonical(message) => message,
            error => error.to_string(),
        })?;
        // Only a comparison names the source of every paragraph. What it is handed is compared with
        // the original, paragraph by paragraph.
        let compares = |save: &S13SelectiveSave| save.source_paragraphs.is_some();
        let joins_text_controls = !request.selective.as_ref().is_some_and(compares);
        crate::xml::with_fields_in_changes(fields, || {
            write_parts(
                request,
                &original_parts,
                Some(original_docx),
                limits,
                depth,
                ordinals.as_ref(),
                WriteMode {
                    joins_text_controls,
                    tells_pictures: true,
                    ..WriteMode::default()
                },
            )
        })
        .map(|(bytes, report, _)| (bytes, report))
        .map_err(|error| error.to_string())
    })
}

enum WriteError {
    Parse(ParseError),
    RetryWithoutCompleteChanges,
}

impl From<ParseError> for WriteError {
    fn from(error: ParseError) -> Self {
        Self::Parse(error)
    }
}

/// Writes the planned page numbers into the source part they stand in, which the rest of the plan
/// then names by its new digest.
fn numbered_source(
    ids: &mut S13ParagraphIds,
    package: &Package<'_>,
) -> Result<Option<(usize, Vec<u8>)>, ParseError> {
    let Some(numbers) = ids.page_numbers.take() else {
        return Ok(None);
    };
    // What nobody is shown comes back beside the numbers this save writes.
    let same = |part: &&mut S13TouchedPart| part.part == numbers.part;
    for opened in
        (ids.touched_parts.iter_mut().filter(same)).filter_map(|part| part.opened.as_mut())
    {
        let bytes = numbers.write(opened.as_bytes());
        if let Some(text) = bytes.and_then(|bytes| String::from_utf8(bytes).ok()) {
            *opened = text;
        }
    }
    let error = |code, detail: &str| paragraph_patch_save_error(&numbers.part, None, code, detail);
    let index = package.positions.get(package.resolve_path(&numbers.part));
    let (index, (_, source)) = index
        .and_then(|index| Some((*index, package.original.get(*index)?)))
        .ok_or_else(|| error(PatchErrorCode::MissingSource, "source part is missing"))?;
    let digest = |bytes: &[u8]| format!("{:x}", crate::sha256::digest(bytes));
    let was = digest(source);
    if was != numbers.sha256.to_ascii_lowercase() {
        // Over another package the part is written from the model, which holds the numbers.
        let patched = &ids.patched_parts;
        if !patched.iter().any(|part| part.part == numbers.part) {
            return Ok(None);
        }
        return Err(error(
            PatchErrorCode::SourceDigestMismatch,
            "source part digest differs",
        ));
    }
    let bytes = numbers.write(source).ok_or_else(|| {
        error(
            PatchErrorCode::InvalidPlan,
            "page number is not in the source",
        )
    })?;
    let now = digest(&bytes);
    let spliced = ids.spliced_parts.iter_mut();
    let named = spliced.map(|part| (&part.part, &mut part.sha256)).chain(
        ids.whole_parts
            .iter_mut()
            .map(|part| (&part.part, &mut part.sha256)),
    );
    for (part, sha256) in named {
        if *part == numbers.part && sha256.to_ascii_lowercase() == was {
            sha256.clone_from(&now);
        }
    }
    if let Some(sections) = &mut ids.section_edits
        && sections.sha256.to_ascii_lowercase() == was
    {
        sections.sha256 = now;
    }
    Ok(Some((index, bytes)))
}

fn write_parts(
    mut request: S13SaveRequest,
    original_parts: &[(String, Vec<u8>)],
    source: Option<&[u8]>,
    limits: crate::ParseLimits,
    depth: usize,
    body_source_ordinals: Option<&BodySourceOrdinals>,
    mode: WriteMode,
) -> Result<SaveWithPatches, ParseError> {
    request.determinism.validate()?;
    let mut budget = crate::xml::ParseBudget::new(&limits);
    let document_path = crate::relationships::office_document_path(original_parts, &mut budget)?;
    let mut package = Package::new(original_parts, document_path);
    let commented = |ids: &S13ParagraphIds| {
        ids.spliced_parts.iter().any(|part| {
            part.part != COMMENTS_PART
                && package.has_comment_markers(&part.part)
                && !ids
                    .patched_parts
                    .iter()
                    .any(|patch| patch.part == part.part)
        })
    };
    let retry = (mode.complete_changes && request.paragraph_ids.as_ref().is_some_and(commented))
        .then(|| Box::new(request.clone()));
    let numbered = request
        .paragraph_ids
        .as_mut()
        .map_or(Ok(None), |ids| numbered_source(ids, &package))?;
    package.numbered = numbered
        .as_ref()
        .map(|(index, bytes)| (*index, bytes.as_slice()));
    match write_package(
        request,
        package,
        source,
        &limits,
        depth,
        body_source_ordinals,
        mode,
    ) {
        Ok(saved) => Ok(saved),
        Err(WriteError::Parse(error)) => Err(error),
        Err(WriteError::RetryWithoutCompleteChanges) => write_parts(
            *retry.expect("a commented splice kept the original request"),
            original_parts,
            source,
            limits,
            depth,
            body_source_ordinals,
            WriteMode {
                complete_changes: false,
                ..mode
            },
        ),
    }
}

fn write_package(
    mut request: S13SaveRequest,
    mut package: Package<'_>,
    source: Option<&[u8]>,
    limits: &crate::ParseLimits,
    depth: usize,
    body_source_ordinals: Option<&BodySourceOrdinals>,
    mode: WriteMode,
) -> Result<SaveWithPatches, WriteError> {
    let original_parts = package.original;
    let complete_changes = mode.complete_changes;
    let comment_ids: HashSet<_> = request
        .document
        .comments
        .iter()
        .flatten()
        .map(|comment| super::xml_writer::js_number(comment.id))
        .collect();
    let mut removed_comments = match package.original_bytes(COMMENTS_PART) {
        Some(source) if request.document.comments.is_some() => {
            super::comment_splice::removed_comment_ids(source, &comment_ids)?
        }
        _ => HashSet::new(),
    };
    if let Some(plan) = &request.paragraph_ids {
        for id in &plan.removed_comment_ids {
            if comment_ids.contains(id) {
                return Err(save_error("removed comment is still present").into());
            }
            removed_comments.insert(id.clone());
        }
    }
    if let Some(ids) = &mut request.paragraph_ids {
        let patched_parts = &ids.patched_parts;
        ids.spliced_parts.retain(|part| {
            (part.table_patches.is_empty() && part.replaced.is_empty())
                || (request.selective.is_none()
                    && part.part != COMMENTS_PART
                    && !patched_parts
                        .iter()
                        .any(|patched| patched.part == part.part)
                    && package
                        .original_bytes(package.resolve_path(&part.part))
                        .is_some_and(|original| {
                            format!("{:x}", crate::sha256::digest(original))
                                == part.sha256.to_ascii_lowercase()
                        }))
        });
        for part in &ids.spliced_parts {
            if LEGACY_PARAGRAPHS == LegacyPolicy::Fail
                && let Some(legacy) = part.legacy_paragraphs.first()
            {
                return Err(paragraph_patch_save_error(
                    &part.part,
                    Some(legacy.ordinal),
                    legacy.code,
                    &legacy.detail,
                )
                .into());
            }
            if part.changed.is_empty()
                && part.inserted.is_empty()
                && part.removed.is_empty()
                && part.paragraph_patches.is_empty()
                && part.legacy_paragraphs.is_empty()
                && part.table_patches.is_empty()
            {
                continue;
            }
            let error =
                |code, detail: &str| paragraph_patch_save_error(&part.part, None, code, detail);
            let original = package
                .original_bytes(package.resolve_path(&part.part))
                .ok_or_else(|| error(PatchErrorCode::MissingSource, "source part is missing"))?;
            if format!("{:x}", crate::sha256::digest(original)) != part.sha256.to_ascii_lowercase()
            {
                return Err(error(
                    PatchErrorCode::SourceDigestMismatch,
                    "source part digest differs",
                )
                .into());
            }
            if ids
                .patched_parts
                .iter()
                .any(|patched| patched.part == part.part)
                || request.selective.is_some()
                || part.part == COMMENTS_PART
            {
                return Err(error(
                    PatchErrorCode::InvalidPlan,
                    "paragraph patches conflict with save mode",
                )
                .into());
            }
        }
    }
    if let Some(sources) = request
        .selective
        .as_ref()
        .and_then(|selective| selective.source_paragraphs.as_ref())
    {
        if request
            .selective
            .as_ref()
            .is_some_and(|selective| !selective.changed_para_ids.is_empty())
        {
            return Err(save_error(
                "source paragraphs and changed paragraph ids cannot be combined",
            )
            .into());
        }
        let replaced: HashSet<usize> = sources
            .paragraphs
            .iter()
            .map(|source| source.block)
            .collect();
        normalize_saved_comment_references(&mut request, |_, story| match story {
            SavedStory::Body => Written::Blocks(replaced.clone()),
            _ => Written::Nothing,
        });
        let sources = request
            .selective
            .as_ref()
            .and_then(|selective| selective.source_paragraphs.as_ref())
            .expect("source paragraphs were just read");
        let original = package
            .bytes("word/document.xml")
            .ok_or_else(|| save_error("selective save has no word/document.xml"))?;
        let mut context = SerializerContext::new(&request.determinism)?;
        set_story_drawings(&mut context, &package, "word/document.xml");
        let patched =
            build_source_patched_document_xml(&request.document, original, sources, &mut context)?;
        package.set_text("word/document.xml", patched);
        keep_marks_once(&mut package, &mut context);
        update_core_part(&request.options, &mut package, context.now());
        let bytes = finish_package(&mut package, source, mode, &mut context)?;
        return Ok((bytes, context.take_report(), context.patched_paragraphs));
    }
    let relationships: IndexMap<_, _> = request.relationship_entries.iter().cloned().collect();
    let projected = request.paragraph_ids.is_some();
    let unplanned = mode.reports_unplanned && !projected && request.selective.is_none();
    let knows_the_edits = projected && request.selective.is_none();
    let paragraph_ids = request.paragraph_ids.take().unwrap_or_default();
    paragraph_ids.validate()?;
    if let Some(sections) = &paragraph_ids.section_edits {
        let original = package
            .original_bytes(&package.document_path)
            .ok_or_else(|| save_error("section source part unavailable"))?;
        if format!("{:x}", crate::sha256::digest(original)) != sections.sha256.to_ascii_lowercase()
        {
            return Err(save_error("section source digest mismatch").into());
        }
    }
    if let Some(sections) = &paragraph_ids.section_edits {
        if sections.only_sections {
            let original = package
                .original_bytes(&package.document_path)
                .and_then(|bytes| std::str::from_utf8(bytes).ok())
                .ok_or_else(|| save_error("section source XML unavailable"))?;
            let patched = super::section_patch::patch_sections(original, original, &sections.edits)
                .ok_or_else(|| save_error("unsafe section XML patch"))?;
            package.set_text("word/document.xml", patched);
            update_core_part(&request.options, &mut package, &request.determinism.now);
            let mut context = SerializerContext::new(&request.determinism)?;
            let bytes = finish_package(&mut package, source, mode, &mut context)?;
            return Ok((bytes, context.take_report(), BTreeMap::new()));
        }
    }
    apply_paragraph_id_assignments(&mut request, &paragraph_ids, &relationships, &package)?;
    let patched: HashMap<&str, &[(u32, String)]> = paragraph_ids
        .patched_parts
        .iter()
        .map(|part| (part.part.as_str(), part.para_ids.as_slice()))
        .collect();
    let mut patched_parts: HashMap<String, Vec<u8>> = patched
        .iter()
        .filter(|(path, _)| {
            **path != COMMENTS_PART
                && (paragraph_ids.section_edits.is_none()
                    || package.resolve_path(path) != package.document_path)
        })
        .filter_map(|(path, ids)| {
            let path = package.resolve_path(path);
            let bytes = package
                .original_bytes(path)
                .and_then(|bytes| patch_part(bytes, ids))?;
            Some((path.to_owned(), bytes))
        })
        .collect();

    let assignments: HashMap<String, BTreeMap<u32, String>> = paragraph_ids
        .assignments_by_part()
        .into_iter()
        .map(|(part, ids)| (package.resolve_path(part).to_owned(), ids))
        .collect();
    let spliced: HashMap<String, &S13SplicedPart> = paragraph_ids
        .spliced_parts
        .iter()
        .filter(|part| part.part != COMMENTS_PART && !patched.contains_key(part.part.as_str()))
        .map(|part| (package.resolve_path(&part.part).to_owned(), part))
        .collect();
    let whole: HashMap<String, &S13WholePart> = paragraph_ids
        .whole_parts
        .iter()
        .filter(|part| part.part != COMMENTS_PART && !patched.contains_key(part.part.as_str()))
        .map(|part| (package.resolve_path(&part.part).to_owned(), part))
        .collect();
    let touched: HashMap<String, &S13TouchedPart> = paragraph_ids
        .touched_parts
        .iter()
        .map(|part| (package.resolve_path(&part.part).to_owned(), part))
        .collect();
    let kept_as_source: HashSet<String> = patched_parts.keys().cloned().collect();
    let commented =
        !complete_changes && spliced.keys().any(|path| package.has_comment_markers(path));
    let held_comments = if commented {
        held_comment_markers(&request, &relationships)
    } else {
        super::splice::CommentKeys::new()
    };
    let rewritten_outside_changes = Cell::new(false);
    let stories = StoryParts {
        spliced: &spliced,
        kept_as_source: &kept_as_source,
        whole: &whole,
        touched: &touched,
        assignments: &assignments,
        strict: paragraph_ids.section_edits.is_some(),
        boundaries_stay: paragraph_ids
            .section_edits
            .as_ref()
            .is_none_or(|sections| sections.edits.iter().all(|edit| edit.paragraph.is_none())),
        reports_dropped: projected || unplanned,
        unplanned,
        comment_ids: &comment_ids,
        comments: super::splice::SavedComments {
            deleted: &removed_comments,
            held: &held_comments,
            rewritten_outside_changes: complete_changes.then_some(&rewritten_outside_changes),
        },
        processed: RefCell::new(HashSet::new()),
    };

    let preserved = |path: &str| patched_parts.contains_key(package.resolve_path(path));
    let changed: Option<HashSet<String>> = request
        .selective
        .as_ref()
        .map(|selective| selective.changed_para_ids.iter().cloned().collect());
    normalize_saved_comment_references(&mut request, |request, story| {
        let written = |path: &str| {
            if complete_changes && let Some(part) = spliced.get(package.resolve_path(path)) {
                Written::Spliced(part.changed.iter().copied().collect())
            } else {
                Written::Everything
            }
        };
        let part = |entries: &[(String, HeaderFooter)], index: usize, kind: &str| {
            relationships
                .get(&entries[index].0)
                .filter(|relationship| {
                    relationship.relationship_type == kind
                        && !relationship.target.is_empty()
                        && relationship.target_mode != Some(TargetMode::External)
                })
                .and_then(|relationship| {
                    resolve_relative_path(&package.document_path, &relationship.target).ok()
                })
                .filter(|path| !preserved(path))
                .map_or(Written::Nothing, |path| written(&path))
        };
        let note = |note: &Note, path: &str| {
            if changed.is_some() || preserved(path) || note.verbatim_xml.is_some() {
                Written::Nothing
            } else {
                written(path)
            }
        };
        match story {
            SavedStory::Body if preserved("word/document.xml") => Written::Nothing,
            SavedStory::Body => changed
                .clone()
                .map_or_else(|| written(&package.document_path), Written::Paragraphs),
            SavedStory::Header(index) => {
                part(&request.header_entries, index, relationship_types::HEADER)
            }
            SavedStory::Footer(index) => {
                part(&request.footer_entries, index, relationship_types::FOOTER)
            }
            SavedStory::Footnote(index) => note(&request.footnotes[index], "word/footnotes.xml"),
            SavedStory::FootnoteSeparator(index) => {
                note(&request.footnote_separators[index], "word/footnotes.xml")
            }
            SavedStory::Endnote(index) => note(&request.endnotes[index], "word/endnotes.xml"),
            SavedStory::EndnoteSeparator(index) => {
                note(&request.endnote_separators[index], "word/endnotes.xml")
            }
        }
    });

    let mut pictures = NewPictures::default();
    if request.selective.is_some() {
        validate_selective_header_footer_parts(&package, &relationships)?;
    } else {
        pictures = process_new_images(&mut request, &relationships, &mut package)?;
        pictures.unread.extend(process_new_watermark_images(
            &mut request,
            &relationships,
            &mut package,
        )?);
        process_new_hyperlinks(&mut request, &relationships, &mut package)?;
    }

    let mut context = SerializerContext::new(&request.determinism)?;
    if mode.tells_pictures && !pictures.told.is_empty() {
        context.warn(format!(
            "DOCX_NEW_PICTURES {}",
            serde_json::to_string(&pictures.told).expect("strings and integers")
        ));
    }
    for part in pictures.unread {
        context.add_structure_dropped(super::context::DroppedStructure {
            part,
            dropped: vec!["w:drawing".to_owned()],
            paragraphs: Vec::new(),
        });
    }
    context.package_depth = depth;
    for (path, xml) in &paragraph_ids.opened_fields {
        let source = || std::str::from_utf8(package.original_bytes(path)?).ok();
        let xml = xml.as_deref().or_else(source);
        if let Some(opened) = xml.and_then(super::field_data::OpenedFields::new) {
            context.opened_fields.insert(path.clone(), opened);
        }
    }
    context.set_document_source(
        package
            .original_bytes(&package.document_path)
            .and_then(|bytes| std::str::from_utf8(bytes).ok()),
    );
    set_story_drawings(&mut context, &package, &package.document_path);
    let document_xml = if let Some(patched) = patched_parts.remove(&package.document_path) {
        String::from_utf8(patched).map_err(|error| save_error(error.to_string()))?
    } else if let Some(selective) = request.selective.as_ref() {
        let original = package
            .text("word/document.xml")
            .ok_or_else(|| save_error("selective save has no word/document.xml"))?;
        match build_selective_document_xml(
            &request.document,
            &original,
            &selective.changed_para_ids,
            &mut context,
        )? {
            Some(patched) => patched,
            None => {
                context.field_spans = FieldSpans::from_document(
                    &original,
                    &request.document.content,
                    None,
                    |_, paragraph| {
                        emitted_paragraph_id(paragraph)
                            .is_some_and(|id| changed.as_ref().is_some_and(|ids| ids.contains(id)))
                    },
                );
                context.begin_form_data_tokens(&original);
                let serialized = serialize_document_part(&request.document, &mut context);
                let deferred = context.end_form_data_tokens();
                let patched = build_patched_document_xml(
                    &original,
                    &serialized?,
                    &selective.changed_para_ids,
                )
                .ok_or_else(|| save_error("selective document patch is unsafe"))?;
                super::paragraph::reject_form_data_tokens(&patched, &deferred)?;
                patched
            }
        }
    } else {
        let path = package.document_path.clone();
        if let Some(xml) = package
            .original_bytes(&path)
            .and_then(|bytes| std::str::from_utf8(bytes).ok())
        {
            let splice = stories.spliced.get(&path).copied();
            context.field_spans =
                FieldSpans::from_document(xml, &request.document.content, splice, |_, _| true);
        }
        let replay_codes = |context: &mut SerializerContext| {
            if let Some(xml) = package
                .original_bytes(&path)
                .and_then(|bytes| std::str::from_utf8(bytes).ok())
            {
                let ordinals = source_ordinals(body_source_ordinals, source);
                let ordinals = xml.contains("fldChar").then(|| ordinals(&path)).flatten();
                context.field_spans.replay = super::code_spans::plan(
                    xml,
                    &request.document.content,
                    &context.field_spans.paragraphs,
                    projected,
                    ordinals,
                    || crate::s9::source_body_blocks(&package.numbered_parts(), source, limits),
                );
            }
        };
        let keep_section = |written: String| {
            if paragraph_ids.section_edits.is_none()
                && let Some(properties) = request.document.final_section_properties.as_ref()
                && let Some(source) = package
                    .original_bytes(&path)
                    .and_then(|bytes| std::str::from_utf8(bytes).ok())
                && let Some(kept) =
                    super::section_patch::keep_closing_section(source, &written, properties)
            {
                kept
            } else {
                written
            }
        };
        stories.write_keeping(&package, &path, &mut context, &keep_section, &|context| {
            if context.field_spans.whole {
                replay_codes(context);
            }
            serialize_document_part(&request.document, context)
        })?
    };
    context.field_spans = FieldSpans::default();
    let document_xml = if let Some(sections) = &paragraph_ids.section_edits {
        let original = package
            .original_bytes(&package.document_path)
            .and_then(|bytes| std::str::from_utf8(bytes).ok())
            .ok_or_else(|| save_error("section source XML unavailable"))?;
        super::section_patch::patch_sections(original, &document_xml, &sections.edits)
            .ok_or_else(|| save_error("unsafe section XML patch"))?
    } else {
        document_xml
    };
    let even_and_odd =
        super::settings_patch::unwritten_even_and_odd(&request.document, &document_xml);
    package.set_text("word/document.xml", document_xml);
    if let Some(on) = even_and_odd
        && !write_even_and_odd(on, &mut package)
    {
        context.warn("The settings part could not be read, so different even pages were not saved");
    }

    serialize_header_footer_parts(
        &request.header_entries,
        &request.footer_entries,
        &relationships,
        &mut package,
        &mut context,
        &stories,
        &paragraph_ids.opened_watermarks,
    )?;
    let story_parts: Vec<String> = relationships
        .values()
        .filter(|relationship| {
            matches!(
                relationship.relationship_type.as_str(),
                relationship_types::HEADER | relationship_types::FOOTER
            ) && relationship.target_mode != Some(TargetMode::External)
        })
        .filter_map(|relationship| {
            resolve_relative_path(&package.document_path, &relationship.target).ok()
        })
        .collect();
    for path in story_parts {
        if let Some(bytes) = patched_parts.remove(&path) {
            package.set(path, bytes);
        }
    }

    if request.selective.is_none() {
        ensure_header_footer_parts(&relationships, &mut package)?;
        ensure_numbering_part(request.numbering.as_ref(), &mut package)?;
    }

    let patched_comments = patched.get(COMMENTS_PART).and_then(|ids| {
        let companions = comment_companions().map(|path| (path, package.original_bytes(path)));
        patch_comment_parts(package.original_bytes(COMMENTS_PART)?, &companions, ids)
    });
    if let Some(parts) = patched_comments {
        for (path, bytes) in parts {
            package.set(path, bytes);
        }
    } else {
        if comments_need_paragraph_ids(&request.document) {
            let mut reserved = crate::paragraph_identity::package_paragraph_ids(original_parts);
            model_paragraph_ids(&request.document, &mut reserved);
            model_paragraph_ids(&request.header_entries, &mut reserved);
            model_paragraph_ids(&request.footer_entries, &mut reserved);
            for notes in [
                &request.footnotes,
                &request.endnotes,
                &request.footnote_separators,
                &request.endnote_separators,
            ] {
                model_paragraph_ids(notes, &mut reserved);
            }
            context.reserve_paragraph_ids(reserved);
        }
        serialize_comment_parts(
            &request.document,
            &mut package,
            &mut context,
            &request.determinism.seed,
            !patched.contains_key(COMMENTS_PART) && !assignments.contains_key(COMMENTS_PART),
        )?;
    }

    let document_rels = package
        .text(&package.document_relationships_path)
        .unwrap_or_default();
    warn_about_dangling_opaque_refs(
        &request.document.content,
        &document_rels,
        &package.document_relationships_path,
        &mut context,
    );
    for entries in [&request.header_entries, &request.footer_entries] {
        for (relationship_id, story) in entries {
            let Some(relationship) = relationships.get(relationship_id) else {
                continue;
            };
            let Ok(rels_path) = owner_relationships_path(&package, &relationship.target) else {
                continue;
            };
            let rels_xml = package.text(&rels_path).unwrap_or_default();
            warn_about_dangling_opaque_refs(&story.content, &rels_xml, &rels_path, &mut context);
        }
    }
    for (notes, rels_path) in [
        (
            &request.footnote_separators,
            "word/_rels/footnotes.xml.rels",
        ),
        (&request.footnotes, "word/_rels/footnotes.xml.rels"),
        (&request.endnote_separators, "word/_rels/endnotes.xml.rels"),
        (&request.endnotes, "word/_rels/endnotes.xml.rels"),
    ] {
        let rels_xml = package.text(rels_path).unwrap_or_default();
        for note in notes {
            warn_about_dangling_opaque_refs(&note.content, &rels_xml, rels_path, &mut context);
        }
    }

    if request.selective.is_none() {
        for (kind, mut notes, content, serialize) in [
            (
                &FOOTNOTES,
                request.footnote_separators,
                request.footnotes,
                serialize_footnotes_part
                    as fn(&[Note], &mut SerializerContext) -> Result<String, ParseError>,
            ),
            (
                &ENDNOTES,
                request.endnote_separators,
                request.endnotes,
                serialize_endnotes_part,
            ),
        ] {
            let path = kind.path;
            notes.extend(content);
            if let Some(bytes) = patched_parts.remove(path) {
                package.set(path, bytes);
            } else if !notes.is_empty() {
                if let Some(source) = package
                    .original_bytes(path)
                    .and_then(|bytes| std::str::from_utf8(bytes).ok())
                {
                    context.field_spans = FieldSpans::from_notes(
                        source,
                        path,
                        &notes,
                        stories.spliced.get(path).copied(),
                    );
                }
                let separators =
                    (!package.contains(path)).then(|| with_separators(&mut notes, kind));
                let xml = stories.write(&package, path, &mut context, |context| {
                    serialize(&notes, context)
                });
                context.field_spans = FieldSpans::default();
                package.set_text(path, xml?);
                if let Some(separators) = separators {
                    relate_notes_part(kind, &separators, &relationships, &mut package);
                }
                ensure_note_styles(kind, &mut package);
            }
        }
    }

    for part in &paragraph_ids.spliced_parts {
        if part.table_patches.is_empty()
            && (!part.paragraph_patches.is_empty() || !part.legacy_paragraphs.is_empty())
            && !stories
                .processed
                .borrow()
                .contains(package.resolve_path(&part.part))
        {
            return Err(paragraph_patch_save_error(
                &part.part,
                None,
                PatchErrorCode::InvalidPlan,
                "paragraph patch part was not written",
            )
            .into());
        }
    }
    if !removed_comments.is_empty() {
        let mut parts = HashSet::from([package.document_path.clone()]);
        for relationship in relationships.values() {
            if matches!(
                relationship.relationship_type.as_str(),
                relationship_types::HEADER
                    | relationship_types::FOOTER
                    | relationship_types::FOOTNOTES
                    | relationship_types::ENDNOTES
            ) {
                parts.insert(resolve_relative_path(
                    &package.document_path,
                    &relationship.target,
                )?);
            }
        }
        let updated = package
            .refs()
            .into_iter()
            .filter(|(path, _)| parts.contains(path))
            .map(|(path, bytes)| {
                let xml =
                    std::str::from_utf8(bytes).map_err(|error| save_error(error.to_string()))?;
                let cleaned = super::splice::remove_comment_markers(xml, &removed_comments)
                    .ok_or_else(|| save_error("deleted comment markers could not be removed"))?;
                Ok((path, cleaned))
            })
            .collect::<Result<Vec<_>, ParseError>>()?;
        for (path, xml) in updated {
            package.set_text(path, xml);
        }
    }
    // Only a save that names the paragraphs the edits touched can tell whose data is still right.
    if knows_the_edits {
        let touched = |path: &str, source: &str| -> Option<HashSet<u32>> {
            let planned = stories.touched.get(path).map(|part| &part.touched);
            let changed = stories.spliced.get(path).filter(|part| {
                format!("{:x}", crate::sha256::digest(source.as_bytes()))
                    == part.sha256.to_ascii_lowercase()
            });
            if planned.is_none() && changed.is_none() {
                return None;
            }
            let changed = changed.map(|part| part.changed.iter().chain(&part.removed));
            let touched = changed
                .into_iter()
                .flatten()
                .chain(planned.into_iter().flatten())
                .copied()
                .collect();
            Some(touched)
        };
        let ordinals = source_ordinals(body_source_ordinals, source);
        for (path, lost) in restore_field_data(&mut package, &assignments, ordinals, touched) {
            for paragraph in lost {
                context.add_dropped_paragraph(&path, paragraph);
            }
        }
    }
    number_copied_groups(&mut package);
    keep_marks_once(&mut package, &mut context);
    update_core_part(&request.options, &mut package, context.now());
    let bytes = finish_package(&mut package, source, mode, &mut context)?;
    Ok((bytes, context.take_report(), context.patched_paragraphs))
}

/// The part a save of the whole body names its paragraphs' source ordinals for, with them, when
/// they are those of `source`.
fn source_ordinals<'a>(
    ordinals: Option<&'a BodySourceOrdinals>,
    source: Option<&[u8]>,
) -> impl Fn(&str) -> Option<&'a [Option<u32>]> {
    move |path| {
        let ordinals = ordinals.filter(|ordinals| ordinals.part == path)?;
        let digest = format!("{:x}", crate::sha256::digest(source?));
        (digest == ordinals.package_sha256).then_some(ordinals.ordinals.as_slice())
    }
}

/// Puts the field data the written parts lost back into the paragraphs nobody `touched`, and
/// names by part the source paragraphs whose data is lost.
fn restore_field_data<'a>(
    package: &mut Package,
    assignments: &HashMap<String, BTreeMap<u32, String>>,
    ordinals: impl Fn(&str) -> Option<&'a [Option<u32>]>,
    touched: impl Fn(&str, &str) -> Option<HashSet<u32>>,
) -> Vec<(String, Vec<super::context::DroppedParagraph>)> {
    let mut lost = Vec::new();
    let none = BTreeMap::new();
    for (index, (path, _)) in package.original.iter().enumerate() {
        let Some((source, written)) = package
            .overrides
            .get(&index)
            // An application hands the comments over, and the save cannot tell what it changed.
            .filter(|_| path.ends_with(".xml") && path != COMMENTS_PART)
            .and_then(|written| {
                let source = std::str::from_utf8(package.source(index)?).ok()?;
                Some((source, std::str::from_utf8(written).ok()?))
            })
            .filter(|(source, written)| {
                source.contains("fldData") && !super::field_data::all_there(source, written)
            })
        else {
            continue;
        };
        let Some(touched) = touched(path, source) else {
            continue;
        };
        let assigned = assignments.get(path).unwrap_or(&none);
        let edited = |ordinal| touched.contains(&ordinal);
        let Some(restored) =
            super::field_data::restore(source, written, assigned, || ordinals(path), edited)
        else {
            continue;
        };
        // What an edit took away with its field is no loss.
        let named = restored.lost.into_iter();
        let named = named.filter(|lost| lost.bare || !edited(lost.paragraph.ordinal));
        lost.push((path.clone(), named.map(|lost| lost.paragraph).collect()));
        if let Some(xml) = restored.xml {
            package.overrides.insert(index, xml.into_bytes());
        }
    }
    lost
}

/// Takes every second mark of a comment or note out of the parts this save writes with text (see
/// [`super::single_marks`]) and reports those of notes.
fn keep_marks_once(package: &mut Package, context: &mut SerializerContext) {
    fn text(bytes: &[u8]) -> Option<&str> {
        std::str::from_utf8(bytes).ok()
    }

    let links = document_relationships(package);
    let document = package.document_path.clone();
    let notes = ["/footnotes", "/endnotes"]
        .map(|kind| part_links::related_part(&links, &document, kind, package.paths()));
    for path in [Some(document)].into_iter().chain(notes).flatten() {
        let source = package.original_bytes(&path).and_then(text);
        let written = package.bytes(&path).and_then(text);
        let Some((xml, lost)) = written.and_then(|written| {
            super::single_marks::marks_once(written, source.unwrap_or_default())
        }) else {
            continue;
        };
        if !lost.is_empty() {
            context.add_structure_dropped(super::context::DroppedStructure {
                part: path.clone(),
                dropped: lost.into_iter().map(str::to_owned).collect(),
                paragraphs: Vec::new(),
            });
        }
        package.set_text(path, xml);
    }
}

/// Gives a copied group, canvas or text box, as an added item of a repeating section brings along,
/// a `wp:docPr` id no drawing of the document has. Each is put back from its source by that id, so
/// two that share one are lost at the next save. An id the source part held twice stays.
fn number_copied_groups(package: &mut Package) {
    fn text(bytes: &[u8]) -> Option<&str> {
        std::str::from_utf8(bytes).ok()
    }

    let mut taken: Option<HashSet<u32>> = None;
    let mut written: Vec<usize> = package.overrides.keys().copied().collect();
    crate::sort::sort(&mut written);
    for index in written {
        let (Some(xml), Some(source)) = (
            package.overrides.get(&index).and_then(|bytes| text(bytes)),
            package.source(index).and_then(text),
        ) else {
            continue;
        };
        let mut seen = HashSet::new();
        let mut copies = drawing_ids(xml, |uri| {
            is_group(uri) || uri.ends_with("/wordprocessingShape")
        });
        copies.retain(|(id, _)| !seen.insert(id.clone()));
        if copies.is_empty() {
            continue;
        }
        let held = drawing_ids(source, is_group);
        let (_, boxes) = drawings_in_part(source);
        copies.retain(|(id, _)| {
            boxes.contains_key(id) || held.iter().filter(|(held, _)| held == id).count() == 1
        });
        if copies.is_empty() {
            continue;
        }
        let taken = taken.get_or_insert_with(|| {
            package
                .refs()
                .into_iter()
                .filter_map(|(_, bytes)| text(bytes))
                .flat_map(|xml| drawing_ids(xml, |_| true))
                .filter_map(|(id, _)| id.parse().ok())
                .collect()
        });
        let mut xml = xml.to_owned();
        let free: Vec<_> = copies
            .into_iter()
            .map(|(id, range)| {
                let mut number = id.parse::<u32>().unwrap_or_default();
                loop {
                    number = number % 0x7fff_ffff + 1;
                    if taken.insert(number) {
                        return (range, number.to_string());
                    }
                }
            })
            .collect();
        for (range, number) in free.into_iter().rev() {
            xml.replace_range(range, &number);
        }
        package.overrides.insert(index, xml.into_bytes());
    }
}

fn is_group(uri: &str) -> bool {
    uri.ends_with("/wordprocessingGroup") || uri.ends_with("/wordprocessingCanvas")
}

/// The `wp:docPr` ids of the drawings in `xml` whose graphic `kind` accepts, and where they stand.
fn drawing_ids(xml: &str, kind: impl Fn(&str) -> bool) -> Vec<(String, std::ops::Range<usize>)> {
    use crate::paragraph_identity::{attribute, tags, unescaped};

    let mut found = Vec::new();
    if !xml.contains("docPr") {
        return found;
    }
    let mut properties = None;
    for tag in tags(xml).unwrap_or_default().iter().filter(|tag| !tag.end) {
        match tag.name.rsplit(':').next() {
            Some("drawing") => properties = None,
            Some("docPr") if properties.is_none() => {
                properties = Some(
                    attribute(tag, "id")
                        .and_then(|range| Some((unescaped(xml, range.clone())?, range))),
                );
            }
            Some("graphicData") => {
                let uri = attribute(tag, "uri").map_or("", |range| &xml[range]);
                found.extend(properties.take().flatten().filter(|_| kind(uri)));
            }
            _ => {}
        }
    }
    found
}

fn set_story_drawings(context: &mut SerializerContext, package: &Package, path: &str) {
    let xml = &package.text(path).unwrap_or_default();
    context.set_chart_drawings(chart_drawings_in_part(xml));
    let (groups, text_boxes) = drawings_in_part(xml);
    context.set_group_drawings(groups);
    context.set_text_box_wrappers(text_boxes);
    context.svg_blips = svg_blips_in_part(xml);
    context.not_pictures = if xml.contains("blip") {
        let links = package.text(&relationship_part_path(path));
        part_links::ids_of_others(&links.unwrap_or_default(), "/image")
    } else {
        HashSet::new()
    };
    context.unlinked_picture = false;
    context.holds_passages = super::permissions::has_markers(xml);
}

/// How many pictures of `xml` have no link to a file.
fn unlinked_pictures(xml: &str) -> usize {
    use crate::paragraph_identity::{attribute, tags};

    let linked = |tag| {
        ["r:embed", "r:link"]
            .iter()
            .any(|name| attribute(tag, name).is_some())
    };
    let tags = tags(xml).unwrap_or_default();
    let blips = tags.iter().filter(|tag| !tag.end && tag.name == "a:blip");
    blips.filter(|tag| !linked(tag)).count()
}

/// The SVG relationship of each PNG relationship whose every use in the part carries that SVG.
fn svg_blips_in_part(xml: &str) -> HashMap<String, String> {
    use crate::paragraph_identity::{Tag, attribute, tags, unescaped};

    let mut blips = HashMap::new();
    if !xml.contains("svgBlip") {
        return blips;
    }
    let Some(tags) = tags(xml) else {
        return blips;
    };
    let relationship = |tag: &Tag<'_>, name: &str| {
        attribute(tag, name)
            .or_else(|| attribute(tag, crate::xml::local_name(name)))
            .and_then(|range| unescaped(xml, range))
    };
    let mut excluded = HashSet::new();
    let mut path: Vec<(&str, &Tag<'_>, Vec<String>)> = Vec::new();
    for tag in &tags {
        if !tag.end {
            let name = crate::xml::local_name(tag.name);
            if name == "imagedata" {
                excluded.extend(relationship(tag, "r:id"));
            }
            if name == "svgBlip"
                && let [.., ("blip", _, ids), ("extLst", ..), ("ext", ext, _)] = path.as_mut_slice()
                && attribute(ext, "uri")
                    .and_then(|range| unescaped(xml, range))
                    .is_some_and(|uri| uri.eq_ignore_ascii_case(SVG_BLIP_EXTENSION_URI))
                && let Some(id) = relationship(tag, "r:embed")
                && !id.is_empty()
            {
                ids.push(id);
            }
            path.push((name, tag, Vec::new()));
        }
        if (tag.end || tag.empty)
            && let Some(("blip", blip, mut ids)) = path.pop()
        {
            ids.dedup();
            let Some(png) = relationship(blip, "r:embed") else {
                excluded.extend(relationship(blip, "r:link"));
                continue;
            };
            match ids.as_slice() {
                [svg] if blips.get(&png).is_none_or(|previous| previous == svg) => {
                    blips.insert(png, svg.clone());
                }
                _ => {
                    excluded.insert(png);
                }
            }
        }
    }
    blips.retain(|id, _| !id.is_empty() && !excluded.contains(id));
    blips
}

/// The part's source drawings by `wp:docPr` id, without ids used twice: each `w:drawing` whose
/// graphic is a group or canvas, and each `mc:AlternateContent` whose first drawing is a text box.
fn drawings_in_part(
    xml: &str,
) -> (
    HashMap<String, String>,
    HashMap<String, super::context::TextBoxSource>,
) {
    use crate::paragraph_identity::{Tag, attribute, tags, unescaped};
    use crate::xml::local_name;

    let mut groups = HashMap::new();
    let mut text_boxes = HashMap::new();
    let grouped = xml.contains("/wordprocessingGroup") || xml.contains("/wordprocessingCanvas");
    let wrapped = xml.contains("AlternateContent") && xml.contains("txbxContent");
    if !grouped && !wrapped {
        return (groups, text_boxes);
    }
    let Some(tags) = tags(xml) else {
        return (groups, text_boxes);
    };
    let declarations = |tag: &Tag<'_>| -> Vec<(String, String)> {
        tag.attributes
            .iter()
            .filter_map(|(name, range)| {
                name.strip_prefix("xmlns:")
                    .map(|prefix| (prefix.to_owned(), xml[range.clone()].to_owned()))
            })
            .collect()
    };
    let mut repeated = [HashSet::new(), HashSet::new()];
    let mut depth = 0usize;
    let mut scopes: Vec<Vec<(String, String)>> = Vec::new();
    let mut open: Vec<(usize, usize)> = Vec::new();
    let mut parents: Vec<usize> = Vec::new();
    for (index, tag) in tags.iter().enumerate() {
        let name = local_name(tag.name);
        let holds_drawing = matches!(name, "drawing" | "AlternateContent");
        if tag.end {
            depth = depth.saturating_sub(1);
            scopes.pop();
            parents.pop();
            if !holds_drawing || open.last().is_none_or(|(at, _)| *at != depth) {
                continue;
            }
            let Some((_, first)) = open.pop() else {
                continue;
            };
            let inner = &tags[first + 1..index];
            let find = |name: &str| {
                inner
                    .iter()
                    .find(|tag| !tag.end && local_name(tag.name) == name)
            };
            let wrapper = name == "AlternateContent";
            let kept = find("graphicData")
                .and_then(|tag| attribute(tag, "uri"))
                .map(|range| &xml[range])
                .is_some_and(|uri| {
                    if wrapper {
                        uri.ends_with("/wordprocessingShape")
                            && find("txbxContent").is_some()
                            && inner.iter().all(|tag| tag.name.contains(':'))
                    } else {
                        uri.ends_with("/wordprocessingGroup")
                            || uri.ends_with("/wordprocessingCanvas")
                    }
                });
            let id = find("docPr")
                .and_then(|tag| attribute(tag, "id"))
                .and_then(|range| unescaped(xml, range));
            let Some(id) = id.filter(|_| kept) else {
                continue;
            };
            if !wrapper {
                let span = &xml[tags[first].range.start..tag.range.end];
                let bound = with_inherited_bindings(span, tags[first].name, Vec::new(), &scopes);
                if let Some(bound) = bound
                    && groups.insert(id.clone(), bound).is_some()
                {
                    repeated[0].insert(id);
                }
                continue;
            }
            let own = |first: usize, last: usize, scopes: &[Vec<(String, String)>]| {
                let span = &xml[tags[first].range.start..tags[last].range.end];
                let own = declarations(&tags[first]);
                let mut listed = listed_prefixes(xml, &tags[first..last]);
                listed.retain(|prefix| own.iter().all(|(name, _)| name != prefix));
                keeps_meaning(span, &listed, scopes)
                    .then(|| with_inherited_bindings(span, tags[first].name, listed, scopes))
                    .flatten()
            };
            let Some(source) = own(first, index, &scopes) else {
                continue;
            };
            // The run around it, if there is nothing but its properties in front and nothing behind.
            let run = parents.last().copied().filter(|&run| {
                let front = &tags[run + 1..first];
                let closes = |tag: &Tag<'_>| tag.end || tag.empty;
                local_name(tags[run].name) == "r"
                    && tags.get(index + 1).is_some_and(|tag| tag.end)
                    && (front.is_empty()
                        || local_name(front[0].name) == "rPr"
                            && local_name(front[front.len() - 1].name) == "rPr"
                            && closes(&front[front.len() - 1])
                            && front
                                .iter()
                                .filter(|tag| local_name(tag.name) == "rPr")
                                .count()
                                == if front[0].empty { 1 } else { 2 })
            });
            let run = run.and_then(|run| own(run, index + 1, &scopes[..scopes.len() - 1]));
            let source = super::context::TextBoxSource {
                wrapper: source,
                run,
            };
            if text_boxes.insert(id.clone(), source).is_some() {
                repeated[1].insert(id);
            }
            continue;
        }
        if tag.empty {
            continue;
        }
        if holds_drawing {
            open.push((depth, index));
        }
        depth += 1;
        scopes.push(declarations(tag));
        parents.push(index);
    }
    groups.retain(|id, _| !repeated[0].contains(id));
    text_boxes.retain(|id, _| !repeated[1].contains(id));
    (groups, text_boxes)
}

/// The namespace prefixes that attribute values of `tags` name, as `Requires` does.
fn listed_prefixes<'a>(xml: &'a str, tags: &[crate::paragraph_identity::Tag<'_>]) -> Vec<&'a str> {
    tags.iter()
        .filter(|tag| !tag.end)
        .flat_map(|tag| &tag.attributes)
        .filter(|(name, _)| crate::xml::lists_prefixes(crate::xml::local_name(name)))
        .flat_map(|(_, range)| xml[range.clone()].split_whitespace())
        .map(|token| token.split_once(':').map_or(token, |(prefix, _)| prefix))
        .collect()
}

/// Whether each prefix `span` takes from an enclosing element means the same in a written part,
/// whose root binds the standard prefixes itself and keeps the source root's other bindings.
fn keeps_meaning(span: &str, listed: &[&str], scopes: &[Vec<(String, String)>]) -> bool {
    super::splice::required_prefixes(span).is_some_and(|required| {
        required
            .into_iter()
            .chain(listed.iter().copied())
            .all(|prefix| {
                let bound = scopes
                    .iter()
                    .rev()
                    .flat_map(|scope| scope.iter().rev())
                    .find(|(name, _)| *name == prefix)
                    .map(|(_, uri)| uri.as_str());
                crate::xml::canonical_namespace(prefix)
                    .is_none_or(|standard| bound.is_none_or(|uri| uri == standard))
            })
    })
}

/// `span` with the bindings its prefixes take from the elements between it and the root.
fn with_inherited_bindings(
    span: &str,
    name: &str,
    listed: Vec<&str>,
    scopes: &[Vec<(String, String)>],
) -> Option<String> {
    let mut required = super::splice::required_prefixes(span)?;
    required.extend(listed);
    let mut bindings = String::new();
    for prefix in required {
        if prefix == "xml" || prefix == "xmlns" {
            continue;
        }
        if let Some((_, uri)) = scopes
            .iter()
            .skip(1)
            .rev()
            .flat_map(|scope| scope.iter().rev())
            .find(|(bound, _)| *bound == prefix)
        {
            bindings.push_str(&format!(" xmlns:{prefix}=\"{uri}\""));
        }
    }
    let mut output = span.to_owned();
    output.insert_str(name.len() + 1, &bindings);
    Some(output)
}

/// Authored chart placements in one story part, keyed by relationship id.
fn chart_drawings_in_part(xml: &str) -> HashMap<String, String> {
    let mut drawings = HashMap::new();
    let drawing_name = declared_prefix(xml, &WORDPROCESSINGML_URIS, "w") + ":drawing";
    let chart_name = declared_prefix(xml, &CHART_URIS, "c") + ":chart";
    if !xml.contains(&chart_name) {
        return drawings;
    }
    let Some(tags) = crate::paragraph_identity::tags(xml) else {
        return drawings;
    };
    let mut open = None;
    for (index, tag) in tags.iter().enumerate() {
        if tag.name != drawing_name || tag.empty {
            continue;
        }
        if !tag.end {
            open = Some(index);
            continue;
        }
        // a chart belongs to the innermost drawing around it
        let Some(first) = open.take() else {
            continue;
        };
        let id = tags[first..index]
            .iter()
            .find(|tag| !tag.end && tag.name == chart_name)
            .and_then(|chart| {
                let named = |wanted: fn(&str) -> bool| {
                    chart.attributes.iter().find(|(name, _)| wanted(name))
                };
                named(|name| name == "r:id").or_else(|| {
                    named(|name| {
                        name == "id" || (name.ends_with(":id") && !name.starts_with("xmlns:"))
                    })
                })
            });
        if let Some((_, id)) = id {
            drawings
                .entry(xml[id.clone()].to_owned())
                .or_insert_with(|| xml[tags[first].range.start..tag.range.end].to_owned());
        }
    }
    drawings
}

/// Namespace URIs a part may bind the drawing placement prefix to.
const WORDPROCESSINGML_URIS: [&str; 2] = [
    crate::xml::namespaces::W,
    "http://purl.oclc.org/ooxml/wordprocessingml/main",
];

/// Namespace URIs a part may bind the chart reference prefix to.
const CHART_URIS: [&str; 2] = [
    "http://schemas.openxmlformats.org/drawingml/2006/chart",
    "http://purl.oclc.org/ooxml/drawingml/chart",
];

/// Prefix the root element binds to one of `uris`, or `fallback` when the
/// part declares none.
fn declared_prefix(xml: &str, uris: &[&str], fallback: &str) -> String {
    let Some(end) = root_tag_end(xml) else {
        return fallback.to_owned();
    };
    let tag = &xml[..end];
    let bytes = tag.as_bytes();
    let mut cursor = 0;
    while let Some(found) = tag[cursor..].find("xmlns:") {
        let mut at = cursor + found + "xmlns:".len();
        let name_start = at;
        while matches!(
            bytes.get(at),
            Some(b'A'..=b'Z' | b'a'..=b'z' | b'0'..=b'9' | b'_' | b'-' | b'.')
        ) {
            at += 1;
        }
        let prefix = &tag[name_start..at];
        while matches!(bytes.get(at), Some(b' ' | b'\t' | b'\r' | b'\n')) {
            at += 1;
        }
        let mut next = at + 1;
        if bytes.get(at) != Some(&b'=') || prefix.is_empty() {
            cursor = cursor + found + 1;
            continue;
        }
        while matches!(bytes.get(next), Some(b' ' | b'\t' | b'\r' | b'\n')) {
            next += 1;
        }
        let Some(quote) = bytes
            .get(next)
            .copied()
            .filter(|q| matches!(q, b'\'' | b'"'))
        else {
            cursor = cursor + found + 1;
            continue;
        };
        let value_start = next + 1;
        let Some(value_len) = tag[value_start..].find(quote as char) else {
            cursor = cursor + found + 1;
            continue;
        };
        if uris.contains(&tag[value_start..value_start + value_len].as_ref()) {
            return prefix.to_owned();
        }
        cursor = value_start + value_len + 1;
    }
    fallback.to_owned()
}

/// End of the first element's opening tag, skipping declarations and comments.
fn root_tag_end(xml: &str) -> Option<usize> {
    let mut cursor = 0;
    loop {
        let start = xml[cursor..].find('<')? + cursor;
        match xml.as_bytes().get(start + 1) {
            Some(b'?') => cursor = xml[start..].find("?>")? + start + 2,
            Some(b'!') if xml[start..].starts_with("<!--") => {
                cursor = xml[start..].find("-->")? + start + 4;
            }
            Some(b'!') => cursor = find_tag_end(xml.as_bytes(), start)? + 1,
            Some(_) => return find_tag_end(xml.as_bytes(), start),
            None => return None,
        }
    }
}

fn update_core_part(options: &S13SaveOptions, package: &mut Package, now: &str) {
    if (options.update_modified_date || options.modified_by.is_some())
        && let Some(core_xml) = package.text("docProps/core.xml")
    {
        let updated = update_core_properties(
            &core_xml,
            options.update_modified_date,
            options.modified_by.as_deref(),
            now,
        );
        package.set_text("docProps/core.xml", updated);
    }
}

/// The parts a save wrote anew, each with what that left out.
type JoinedParts = Vec<(String, Option<super::context::DroppedStructure>)>;

/// The parts whose content controls that hold text alone hold more, with each of those written as
/// [`with_text_controls_alone`](super::text_controls::with_text_controls_alone) does, and what that
/// left out.
fn joined_text_controls(
    document: &str,
    parts: &[(String, &[u8])],
) -> Vec<(String, String, Option<super::context::DroppedStructure>)> {
    let part = |path: &str| {
        let (path, bytes) = parts
            .iter()
            .find(|(part, _)| part.eq_ignore_ascii_case(path))?;
        Some((path.clone(), std::str::from_utf8(bytes).ok()?))
    };
    let links = |path: &str| {
        let links = part(&crate::relationships::relationship_part_path(path));
        links.map_or("", |(_, links)| links)
    };
    let stories = part_links::story_parts(links(document), document);
    stories
        .iter()
        .filter_map(|path| {
            let (path, xml) = part(path)?;
            let (xml, lost) = super::text_controls::with_text_controls_alone(xml, links(&path))?;
            let lost = (!lost.is_empty()).then(|| super::context::DroppedStructure {
                part: path.clone(),
                dropped: lost.into_iter().map(str::to_owned).collect(),
                paragraphs: Vec::new(),
            });
            Some((path, xml, lost))
        })
        .collect()
}

/// Internal to this workspace's crates, with no stability promise.
/// A saved package with every content control that holds text alone written as such a control is, the
/// parts that changed for it and what it left out. `None` when none did.
#[doc(hidden)]
pub fn with_text_controls_joined(saved: &[u8]) -> Result<Option<(Vec<u8>, JoinedParts)>, String> {
    let held = ooxml_opc::unzip_parts_where(saved, u64::MAX, |path| {
        path.ends_with(".xml") || path.ends_with(".rels")
    })?;
    let limits = save_limits();
    let mut budget = crate::xml::ParseBudget::new(&limits);
    let document = crate::relationships::office_document_path(&held, &mut budget)
        .map_err(|error| error.to_string())?;
    let parts: Vec<_> = (held.iter().map(|(path, xml)| (path.clone(), &xml[..]))).collect();
    let joined = joined_text_controls(&document, &parts);
    if joined.is_empty() {
        return Ok(None);
    }
    let mut parts = ooxml_opc::unzip_parts(saved)?;
    let mut changed = Vec::new();
    for (path, xml, lost) in joined {
        for (_, bytes) in parts.iter_mut().filter(|(part, _)| *part == path) {
            *bytes = xml.clone().into_bytes();
        }
        changed.push((path, lost));
    }
    Ok(Some((
        ooxml_opc::rezip_parts_preserving(&parts, saved)?,
        changed,
    )))
}

fn finish_package(
    package: &mut Package,
    source: Option<&[u8]>,
    mode: WriteMode,
    context: &mut SerializerContext,
) -> Result<Vec<u8>, ParseError> {
    if mode.joins_text_controls {
        for (path, xml, lost) in joined_text_controls(&package.document_path, &package.refs()) {
            lost.into_iter()
                .for_each(|lost| context.add_structure_dropped(lost));
            package.set_text(path, xml);
        }
    }
    match source {
        Some(source) => ooxml_opc::rezip_parts_preserving(&package.refs(), source),
        None => ooxml_opc::rezip_parts_borrowed(&package.refs()),
    }
    .map_err(ParseError::Container)
}

/// Edits overlay borrowed `original` entries so unchanged parts are never copied.
#[derive(Debug)]
struct Package<'a> {
    original: &'a [(String, Vec<u8>)],
    /// The original entry this save reads and writes with new page numbers.
    numbered: Option<(usize, &'a [u8])>,
    appended: Vec<(String, Vec<u8>)>,
    overrides: HashMap<usize, Vec<u8>>,
    /// Maps a part path to an index into `original` followed by `appended`.
    positions: HashMap<String, usize>,
    document_path: String,
    document_relationships_path: String,
}

impl<'a> Package<'a> {
    fn new(original: &'a [(String, Vec<u8>)], document_path: String) -> Self {
        let positions = original
            .iter()
            .enumerate()
            .map(|(index, (path, _))| (path.clone(), index))
            .collect();
        let document_relationships_path =
            crate::relationships::relationship_part_path(&document_path);
        Self {
            original,
            numbered: None,
            appended: Vec::new(),
            overrides: HashMap::new(),
            positions,
            document_path,
            document_relationships_path,
        }
    }

    fn resolve_path<'b>(&'b self, path: &'b str) -> &'b str {
        match path {
            "word/document.xml" => &self.document_path,
            "word/_rels/document.xml.rels" => &self.document_relationships_path,
            _ => path,
        }
    }

    fn contains(&self, path: &str) -> bool {
        self.positions.contains_key(self.resolve_path(path))
    }

    fn bytes(&self, path: &str) -> Option<&[u8]> {
        let index = *self.positions.get(self.resolve_path(path))?;
        Some(if index < self.original.len() {
            self.overrides
                .get(&index)
                .map_or(self.source(index)?, Vec::as_slice)
        } else {
            self.appended[index - self.original.len()].1.as_slice()
        })
    }

    fn text(&self, path: &str) -> Option<String> {
        self.bytes(path)
            .map(|bytes| String::from_utf8_lossy(bytes).into_owned())
    }

    /// The part as the source package holds it, ignoring this save's edits.
    fn original_bytes(&self, path: &str) -> Option<&'a [u8]> {
        self.source(*self.positions.get(self.resolve_path(path))?)
    }

    /// The original entries, with the new page numbers.
    fn numbered_parts(&self) -> Cow<'a, [(String, Vec<u8>)]> {
        let mut parts = Cow::Borrowed(self.original);
        if let Some((index, bytes)) = self.numbered {
            parts.to_mut()[index].1 = bytes.to_vec();
        }
        parts
    }

    fn source(&self, index: usize) -> Option<&'a [u8]> {
        match self.numbered {
            Some((numbered, bytes)) if numbered == index => Some(bytes),
            _ => self.original.get(index).map(|(_, bytes)| bytes.as_slice()),
        }
    }

    fn has_comment_markers(&self, path: &str) -> bool {
        self.original_bytes(path)
            .and_then(|bytes| std::str::from_utf8(bytes).ok())
            .is_some_and(|xml| xml.contains("<w:comment"))
    }

    fn set(&mut self, path: impl Into<String>, bytes: Vec<u8>) {
        let path = path.into();
        let path = self.resolve_path(&path).to_owned();
        if let Some(index) = self.positions.get(&path).copied() {
            if index < self.original.len() {
                self.overrides.insert(index, bytes);
            } else {
                self.appended[index - self.original.len()].1 = bytes;
            }
        } else {
            self.positions
                .insert(path.clone(), self.original.len() + self.appended.len());
            self.appended.push((path, bytes));
        }
    }

    fn set_text(&mut self, path: impl Into<String>, xml: String) {
        self.set(path, xml.into_bytes());
    }

    fn paths(&self) -> impl Iterator<Item = &str> {
        self.original
            .iter()
            .map(|(path, _)| path.as_str())
            .chain(self.appended.iter().map(|(path, _)| path.as_str()))
    }

    /// Effective `(path, bytes)` entries in archive order: originals with
    /// overlays applied, then appends.
    fn refs(&self) -> Vec<(String, &[u8])> {
        let mut entries = Vec::with_capacity(self.original.len() + self.appended.len());
        for (index, (path, bytes)) in self.original.iter().enumerate() {
            let bytes = self.source(index).unwrap_or(bytes);
            let bytes = self.overrides.get(&index).map_or(bytes, Vec::as_slice);
            entries.push((path.clone(), bytes));
        }
        entries.extend(
            self.appended
                .iter()
                .map(|(path, bytes)| (path.clone(), bytes.as_slice())),
        );
        entries
    }
}

fn save_error(message: impl Into<String>) -> ParseError {
    ParseError::Canonical(format!("S13 package save: {}", message.into()))
}

fn comments_need_paragraph_ids(document: &DocumentBody) -> bool {
    let valid = |id: Option<&str>| id.is_some_and(|id| parse_paragraph_id(id).is_some());
    document.comments.iter().flatten().any(|comment| {
        !valid(comment.content.last().and_then(|p| p.para_id.as_deref()))
            && !valid(comment.para_id.as_deref())
    })
}

/// Applies the plan's source-paragraph IDs to every serialized part's model.
/// A story of a save request.
#[derive(Clone, Copy, Debug, PartialEq, Eq)]
enum SavedStory {
    Body,
    Header(usize),
    Footer(usize),
    Footnote(usize),
    Endnote(usize),
    FootnoteSeparator(usize),
    EndnoteSeparator(usize),
}

/// What a save writes of a story from its model rather than its source bytes.
enum Written {
    Nothing,
    Everything,
    /// Insertions and paragraphs with these changed source ordinals.
    Spliced(HashSet<u32>),
    /// The paragraphs with these Word paragraph IDs.
    Paragraphs(HashSet<String>),
    /// The top-level paragraphs at these blocks.
    Blocks(HashSet<usize>),
}

impl Written {
    fn holds(&self, location: &ParagraphLocation) -> bool {
        match self {
            Self::Nothing => false,
            Self::Everything => true,
            Self::Spliced(changed) => location
                .source_ordinal
                .is_none_or(|ordinal| changed.contains(&ordinal)),
            Self::Paragraphs(ids) => location.para_id.as_ref().is_some_and(|id| ids.contains(id)),
            Self::Blocks(blocks) => !location.nested && blocks.contains(&location.block),
        }
    }
}

/// Normalizes, across the request's stories, the comment references of what the save writes
/// from its model, which `written` gives for each story.
fn normalize_saved_comment_references(
    request: &mut S13SaveRequest,
    written: impl Fn(&S13SaveRequest, SavedStory) -> Written,
) {
    let stories: Vec<SavedStory> = std::iter::once(SavedStory::Body)
        .chain((0..request.header_entries.len()).map(SavedStory::Header))
        .chain((0..request.footer_entries.len()).map(SavedStory::Footer))
        .chain((0..request.footnotes.len()).map(SavedStory::Footnote))
        .chain((0..request.endnotes.len()).map(SavedStory::Endnote))
        .chain((0..request.footnote_separators.len()).map(SavedStory::FootnoteSeparator))
        .chain((0..request.endnote_separators.len()).map(SavedStory::EndnoteSeparator))
        .collect();
    let writes: Vec<Written> = stories
        .iter()
        .map(|story| written(request, *story))
        .collect();
    let mut blocks = vec![&mut request.document.content];
    blocks.extend(
        request
            .header_entries
            .iter_mut()
            .map(|(_, story)| &mut story.content),
    );
    blocks.extend(
        request
            .footer_entries
            .iter_mut()
            .map(|(_, story)| &mut story.content),
    );
    for notes in [
        &mut request.footnotes,
        &mut request.endnotes,
        &mut request.footnote_separators,
        &mut request.endnote_separators,
    ] {
        blocks.extend(notes.iter_mut().map(|note| &mut note.content));
    }
    normalize_comment_references(&mut blocks, |location| {
        writes[location.story].holds(location)
    });
}

fn apply_paragraph_id_assignments(
    request: &mut S13SaveRequest,
    paragraph_ids: &S13ParagraphIds,
    relationships: &IndexMap<String, Relationship>,
    package: &Package,
) -> Result<(), ParseError> {
    let parts = paragraph_ids.assignments_by_part();
    if parts.is_empty() {
        return Ok(());
    }
    if let Some(ids) = parts.get(package.document_path.as_str()) {
        let comments = request.document.comments.take();
        apply_assignments(&mut request.document, ids)?;
        request.document.comments = comments;
    }
    if let (Some(ids), Some(comments)) =
        (parts.get(COMMENTS_PART), request.document.comments.as_mut())
    {
        apply_assignments(comments, ids)?;
    }
    for entries in [&mut request.header_entries, &mut request.footer_entries] {
        for (relationship_id, story) in entries.iter_mut() {
            let path = relationships
                .get(relationship_id)
                .filter(|relationship| relationship.target_mode != Some(TargetMode::External))
                .and_then(|relationship| {
                    resolve_relative_path(&package.document_path, &relationship.target).ok()
                });
            if let Some(ids) = path.as_deref().and_then(|path| parts.get(path)) {
                apply_assignments(story, ids)?;
            }
        }
    }
    for (path, notes) in [
        ("word/footnotes.xml", &mut request.footnotes),
        ("word/footnotes.xml", &mut request.footnote_separators),
        ("word/endnotes.xml", &mut request.endnotes),
        ("word/endnotes.xml", &mut request.endnote_separators),
    ] {
        if let Some(ids) = parts.get(path) {
            apply_assignments(notes, ids)?;
        }
    }
    Ok(())
}

fn validate_selective_header_footer_parts(
    package: &Package,
    relationships: &IndexMap<String, Relationship>,
) -> Result<(), ParseError> {
    for relationship in relationships.values() {
        if relationship.relationship_type != relationship_types::HEADER
            && relationship.relationship_type != relationship_types::FOOTER
        {
            continue;
        }
        if relationship.target_mode == Some(TargetMode::External) {
            continue;
        }
        let path = resolve_relative_path(&package.document_path, &relationship.target)?;
        if !package.contains(&path) {
            return Err(save_error(format!(
                "selective save cannot register new header/footer part {path}"
            )));
        }
    }
    Ok(())
}

/// The story parts a save may splice into their source XML, and the paragraph IDs it assigns.
struct StoryParts<'r> {
    spliced: &'r HashMap<String, &'r S13SplicedPart>,
    /// Parts that replace whatever is serialized for them with their source bytes.
    kept_as_source: &'r HashSet<String>,
    whole: &'r HashMap<String, &'r S13WholePart>,
    touched: &'r HashMap<String, &'r S13TouchedPart>,
    assignments: &'r HashMap<String, BTreeMap<u32, String>>,
    strict: bool,
    /// No section edit of this save moves a paragraph's section boundary.
    boundaries_stay: bool,
    reports_dropped: bool,
    /// The save has no paragraph identities, so no edit is known to account for a loss.
    unplanned: bool,
    comment_ids: &'r HashSet<String>,
    /// The comments this save deletes, whose markers its splices take out, and the comment
    /// markers its model holds.
    comments: super::splice::SavedComments<'r>,
    processed: RefCell<HashSet<String>>,
}

#[cfg(test)]
thread_local! {
    static HELD_COMMENT_SEARCHES: std::cell::Cell<usize> = const { std::cell::Cell::new(0) };
}

/// The comment markers the stories a save of `request` writes hold: its body, the headers and
/// footers `relationships` lets it write, and its notes.
fn held_comment_markers(
    request: &S13SaveRequest,
    relationships: &IndexMap<String, Relationship>,
) -> super::splice::CommentKeys {
    #[cfg(test)]
    HELD_COMMENT_SEARCHES.with(|searches| searches.set(searches.get() + 1));
    let headers = [
        (&request.header_entries, relationship_types::HEADER),
        (&request.footer_entries, relationship_types::FOOTER),
    ]
    .into_iter()
    .flat_map(|(entries, kind)| {
        entries.iter().filter(move |(relationship_id, _)| {
            written_story_relationship(relationships, relationship_id, kind).is_some()
        })
    })
    .map(|(_, story)| story.content.as_slice());
    let mut held = super::splice::model_comment_markers(
        std::iter::once(request.document.content.as_slice()).chain(headers),
    );
    for note in request
        .footnotes
        .iter()
        .chain(&request.endnotes)
        .chain(&request.footnote_separators)
        .chain(&request.endnote_separators)
    {
        super::splice::note_comment_markers(note, &mut held);
    }
    held
}

/// The relationship the save writes the header or footer `relationship_id` through, if any.
fn written_story_relationship<'r>(
    relationships: &'r IndexMap<String, Relationship>,
    relationship_id: &str,
    relationship_type: &str,
) -> Option<&'r Relationship> {
    relationships.get(relationship_id).filter(|relationship| {
        relationship.relationship_type == relationship_type
            && !relationship.target.is_empty()
            && relationship.target_mode != Some(TargetMode::External)
    })
}

#[derive(Clone, Copy, PartialEq, Eq)]
enum LegacyPolicy {
    Replace,
    Fail,
}

const LEGACY_PARAGRAPHS: LegacyPolicy = LegacyPolicy::Replace;

fn paragraph_patch_save_error(
    part: &str,
    ordinal: Option<u32>,
    code: PatchErrorCode,
    detail: &str,
) -> ParseError {
    save_error(
        ParagraphPatchError {
            part: part.to_owned(),
            ordinal,
            code,
            detail: detail.to_owned(),
        }
        .to_string(),
    )
}

fn patched_paragraphs(
    source: Option<&str>,
    part: &S13SplicedPart,
    context: &mut SerializerContext,
) -> Result<BTreeMap<u32, String>, ParseError> {
    use super::paragraph_patch::{NamespaceScopes, patch_paragraph_v1};
    use crate::paragraph_identity::paragraph_occurrences;

    let error = |ordinal, code, detail: &str| {
        paragraph_patch_save_error(&part.part, Some(ordinal), code, detail)
    };
    let changed: HashSet<u32> = part.changed.iter().copied().collect();
    let paragraphs: HashSet<u32> = part.paragraphs.iter().copied().collect();
    let mut seen = HashSet::new();
    for legacy in &part.legacy_paragraphs {
        if !seen.insert(legacy.ordinal)
            || !changed.contains(&legacy.ordinal)
            || !legacy.code.is_unsupported()
        {
            return Err(error(
                legacy.ordinal,
                PatchErrorCode::InvalidPlan,
                "invalid legacy paragraph",
            ));
        }
        if LEGACY_PARAGRAPHS == LegacyPolicy::Fail {
            return Err(error(legacy.ordinal, legacy.code, &legacy.detail));
        }
        count_replace(context, &part.part, legacy.ordinal, &legacy.detail)?;
    }
    let mut patched = BTreeMap::new();
    let (occurrences, scopes) = if part.paragraph_patches.is_empty() {
        (None, None)
    } else {
        (
            source.and_then(paragraph_occurrences),
            source.map(NamespaceScopes::new),
        )
    };
    for patch in &part.paragraph_patches {
        if !seen.insert(patch.ordinal)
            || !changed.contains(&patch.ordinal)
            || !paragraphs.contains(&patch.ordinal)
        {
            return Err(error(
                patch.ordinal,
                PatchErrorCode::InvalidPlan,
                "invalid patch ordinal",
            ));
        }
        let (source, scopes) = source.zip(scopes.as_ref()).ok_or_else(|| {
            error(
                patch.ordinal,
                PatchErrorCode::MissingSource,
                "source part is missing",
            )
        })?;
        let span = |ordinal: u32| {
            occurrences
                .as_ref()
                .and_then(|occurrences| occurrences.get(ordinal as usize))
                .and_then(|occurrence| super::splice::paragraph_span(source, occurrence))
                .ok_or_else(|| {
                    error(
                        ordinal,
                        PatchErrorCode::MissingSource,
                        "source paragraph is missing",
                    )
                })
        };
        let own = span(patch.ordinal)?;
        let span = span(patch.front.unwrap_or(patch.ordinal))?;
        let mut patch_context = scopes.context(&part.part, span.start);
        patch_context.package_depth = context.package_depth;
        patch_context.keeps_picture = context.keeps_picture;
        let result = if patch.takes_front_as_it_is() {
            Ok(source[span].to_owned())
        } else {
            patch_paragraph_v1(&source[span], patch, &patch_context)
        };
        match result {
            Ok(xml) if patch.front.is_some() => {
                let around = scopes.context(&part.part, own.start).namespaces;
                let line = super::section_patch::Line {
                    xml: &xml,
                    around: &patch_context.namespaces,
                };
                let own = super::section_patch::Line {
                    xml: &source[own],
                    around: &around,
                };
                match super::section_patch::with_section_end(&line, &own) {
                    Some(xml) => {
                        patched.insert(patch.ordinal, xml);
                    }
                    None => count_replace(
                        context,
                        &part.part,
                        patch.ordinal,
                        "ambiguous: the section's end cannot be put into the joined line",
                    )?,
                }
            }
            Ok(xml) => {
                patched.insert(patch.ordinal, xml);
            }
            Err(error)
                if error.code.is_unsupported() && LEGACY_PARAGRAPHS == LegacyPolicy::Replace =>
            {
                count_replace(context, &part.part, patch.ordinal, &error.detail)?;
            }
            Err(error)
                if matches!(
                    error.code,
                    PatchErrorCode::SeedMismatch
                        | PatchErrorCode::PropertyConflict
                        | PatchErrorCode::PatchConflict
                ) && LEGACY_PARAGRAPHS == LegacyPolicy::Replace
                    && part.table_patches.iter().all(|table| table.row_plan) =>
            {
                let code = match error.code {
                    PatchErrorCode::SeedMismatch => "SEED_MISMATCH",
                    PatchErrorCode::PropertyConflict => "PROPERTY_CONFLICT",
                    _ => "PATCH_CONFLICT",
                };
                let detail = format!("ambiguous: writer {code}: {}", error.detail);
                count_replace(context, &part.part, patch.ordinal, &detail)?;
            }
            Err(error) => return Err(save_error(error.to_string())),
        }
    }
    Ok(patched)
}

fn count_replace(
    context: &mut SerializerContext,
    part: &str,
    ordinal: u32,
    detail: &str,
) -> Result<(), ParseError> {
    let (kind, rest) = detail.split_once(':').unwrap_or_default();
    let reason = match kind {
        // No patch failed.
        "unusual" => return Ok(()),
        kind if super::paragraph_patch::REASONS.contains(&kind) => kind.to_owned(),
        "key" | "table" if !rest.is_empty() => {
            let name = rest.split([':', ' ']).next().unwrap_or_default();
            format!("{kind}:{name}")
        }
        // A test shall hear of it. A document is saved for any reason.
        _ if cfg!(debug_assertions) => {
            return Err(paragraph_patch_save_error(
                part,
                Some(ordinal),
                PatchErrorCode::InvalidPlan,
                "replacement reason has no supported kind prefix",
            ));
        }
        _ => "ambiguous".to_owned(),
    };
    context.count_paragraph_replace(&reason);
    Ok(())
}

struct StoryWrite {
    xml: String,
    spliced: bool,
    /// Whether the part was written from the model, every paragraph re-serialized.
    whole: bool,
    /// Whether it was written short only after every other way had failed: what its unchanged
    /// paragraphs lost is reported as for a whole write.
    modeled: bool,
}

impl StoryParts<'_> {
    /// The story part at `path` as `serialize` writes it, or its source XML with only the
    /// paragraphs that need it rewritten when the part is spliced.
    fn write(
        &self,
        package: &Package,
        path: &str,
        context: &mut SerializerContext,
        serialize: impl Fn(&mut SerializerContext) -> Result<String, ParseError>,
    ) -> Result<String, WriteError> {
        self.write_keeping(package, path, context, &|written| written, &serialize)
    }

    /// The part at `path` written whole, also where the save has only some of its paragraphs to
    /// write.
    fn write_anew(
        &self,
        package: &Package,
        path: &str,
        context: &mut SerializerContext,
        serialize: impl Fn(&mut SerializerContext) -> Result<String, ParseError>,
    ) -> Result<String, WriteError> {
        let path = package.resolve_path(path);
        set_story_drawings(context, package, path);
        self.processed.borrow_mut().insert(path.to_owned());
        context.field_spans.whole = true;
        let xml = serialize(context)?;
        let touched = match self.spliced.get(path) {
            Some(part) => self.edited(path, part),
            None => self
                .touched
                .get(path)
                .map(|part| part.touched.clone())
                .unwrap_or_default(),
        };
        self.report_dropped(package, path, &xml, &touched, context);
        self.report_unusual(package, path, &xml, context);
        Ok(xml)
    }

    /// As [`Self::write`], with `keep` given the XML of a part written whole before what that
    /// write dropped is reported.
    fn write_keeping(
        &self,
        package: &Package,
        path: &str,
        context: &mut SerializerContext,
        keep: &dyn Fn(String) -> String,
        serialize: &dyn Fn(&mut SerializerContext) -> Result<String, ParseError>,
    ) -> Result<String, WriteError> {
        let path = package.resolve_path(path);
        let xml = self.write_story(package, path, context, keep, serialize)?;
        self.report_unusual(package, path, &xml, context);
        Ok(xml)
    }

    /// Reports the comments, processing instructions and foreign elements `xml` holds fewer of
    /// than the source of `path`, however it was written.
    fn report_unusual(
        &self,
        package: &Package,
        path: &str,
        xml: &str,
        context: &mut SerializerContext,
    ) {
        if !self.reports_dropped || self.kept_as_source.contains(path) {
            return;
        }
        let source = package.original_bytes(path).map(std::str::from_utf8);
        let Some(Ok(source)) = source else { return };
        if context.unlinked_picture && unlinked_pictures(source) < unlinked_pictures(xml) {
            context.add_structure_dropped(super::context::DroppedStructure {
                part: path.to_owned(),
                dropped: vec!["w:drawing".to_owned()],
                paragraphs: Vec::new(),
            });
        }
        // Such a source holds none, only elements of Word's own, as in a picture an edit took away.
        if crate::xml::reads_as_written(source.as_bytes()) {
            return;
        }
        let dropped = super::splice::dropped_unusual(source, xml);
        if !dropped.is_empty() {
            context.add_structure_dropped(super::context::DroppedStructure {
                part: path.to_owned(),
                dropped,
                paragraphs: Vec::new(),
            });
        }
    }

    fn write_story(
        &self,
        package: &Package,
        path: &str,
        context: &mut SerializerContext,
        keep: &dyn Fn(String) -> String,
        serialize: &dyn Fn(&mut SerializerContext) -> Result<String, ParseError>,
    ) -> Result<String, WriteError> {
        set_story_drawings(context, package, path);
        let Some(part) = self.spliced.get(path) else {
            if self.strict && path == package.document_path {
                return Err(save_error("section save requires a safe paragraph splice").into());
            }
            context.field_spans.whole = true;
            let xml = keep(serialize(context)?);
            let source = package
                .original_bytes(path)
                .and_then(|bytes| std::str::from_utf8(bytes).ok());
            let xml = match (source, self.touched.get(path)) {
                (Some(source), Some(part)) => super::unread::keep_unedited(source, part, xml),
                _ => xml,
            };
            if let Some(whole) = self.whole.get(path)
                && let Some(source) = package
                    .original_bytes(path)
                    .and_then(|bytes| std::str::from_utf8(bytes).ok())
                && format!("{:x}", crate::sha256::digest(source.as_bytes()))
                    == whole.sha256.to_ascii_lowercase()
                && let dropped = dropped_names(dropped_by_formatting(source, &xml), source, &xml)
                && !dropped.is_empty()
            {
                let kept = KeptSource::new(source);
                let assignments = self.assignments.get(path);
                for &ordinal in &whole.changed {
                    record_kept(
                        context,
                        &kept,
                        &whole.part,
                        assignments,
                        ordinal,
                        "part",
                        dropped.clone(),
                    );
                }
                return Ok(source.to_owned());
            }
            let touched: Vec<u32> = self
                .touched
                .get(path)
                .map(|part| part.touched.clone())
                .unwrap_or_default();
            self.report_dropped(package, path, &xml, &touched, context);
            return Ok(xml);
        };
        self.processed.borrow_mut().insert(path.to_owned());
        let source = package
            .original_bytes(path)
            .and_then(|bytes| std::str::from_utf8(bytes).ok());
        let empty = BTreeMap::new();
        let assignments = self.assignments.get(path).unwrap_or(&empty);
        let strict = self.strict && path == package.document_path;
        if part.table_patches.is_empty() && part.replaced.is_empty() {
            let keeps = !strict || self.boundaries_stay;
            let written =
                self.splice(source, part, assignments, strict, keeps, context, serialize)?;
            if !written.whole && !written.modeled {
                return Ok(written.xml);
            }
            let xml = if written.whole {
                keep(written.xml)
            } else {
                written.xml
            };
            let touched = self.edited(path, part);
            self.report_dropped(package, path, &xml, &touched, context);
            return Ok(xml);
        }
        let mut staged = context.clone();
        let keeps = !strict || self.boundaries_stay;
        match self.splice(
            source,
            part,
            assignments,
            strict,
            keeps,
            &mut staged,
            serialize,
        ) {
            Ok(written) if written.spliced => {
                *context = staged;
                let xml = written.xml;
                let cells_change = (part.table_patches.iter()).any(|patch| {
                    !patch.after.is_null() && !super::table_splice::keeps_cells(patch)
                });
                // A passage only some may edit can go from a table that keeps its cells. One that somebody
                // deleted takes its own along.
                let tables_stay = (part.table_patches.iter()).all(|patch| !patch.after.is_null());
                let marks_went = source.is_some_and(|source| {
                    !super::splice::dropped_passage_marks(source, &xml).is_empty()
                });
                if cells_change || tables_stay && marks_went {
                    let touched = self.edited(path, part);
                    self.report_dropped(package, path, &xml, &touched, context);
                }
                Ok(xml)
            }
            Ok(written)
                if !strict
                    && !part.table_patches.is_empty()
                    && (part.table_patches.iter()).all(|table| table.row_plan) =>
            {
                *context = staged;
                let xml = keep(written.xml);
                let touched = self.edited(path, part);
                self.report_dropped(package, path, &xml, &touched, context);
                Ok(xml)
            }
            Err(error) if strict => Err(error),
            Ok(_) if strict => Err(save_error("unsafe section paragraph splice").into()),
            _ if self.comments.complete_changes() && package.has_comment_markers(path) => {
                Err(WriteError::RetryWithoutCompleteChanges)
            }
            _ => {
                context.field_spans.whole = true;
                context.begin_splice(part.paragraphs.iter().copied(), None);
                let xml = serialize(context);
                let written = context.end_splice();
                let mut xml = xml?;
                if let (Some(source), Some(mut written)) = (source, written) {
                    super::unread::keep(source, part, &mut written, &mut xml);
                    super::field_changes::put_back(source, part, &mut written, &mut xml);
                }
                let xml = keep(xml);
                let touched = self.edited(path, part);
                self.report_dropped(package, path, &xml, &touched, context);
                Ok(xml)
            }
        }
    }

    /// The ordinals of the paragraphs `part` removed or changed beyond their run formatting, and
    /// those the planner found touched, as beside a table edit.
    fn edited(&self, path: &str, part: &S13SplicedPart) -> Vec<u32> {
        let mut touched = edited(part);
        if let Some(planned) = self.touched.get(path) {
            touched.extend(&planned.touched);
        }
        touched
    }

    /// Reports the structure a session save's whole write of `path` holds less of than its source,
    /// outside the `touched` paragraphs of the edits, whose structure is theirs to change but for the
    /// marks of passages only some may edit. An unplanned save has no such paragraphs: everything
    /// its write of the part lost is reported.
    fn report_dropped(
        &self,
        package: &Package,
        path: &str,
        xml: &str,
        touched: &[u32],
        context: &mut SerializerContext,
    ) {
        let source = package
            .original_bytes(path)
            .and_then(|bytes| std::str::from_utf8(bytes).ok());
        let Some(source) =
            source.filter(|_| self.reports_dropped && !self.kept_as_source.contains(path))
        else {
            return;
        };
        let from_story = if self.unplanned {
            super::splice::dropped_from_story(source, xml)
        } else {
            dropped_names(super::splice::dropped_from_model(source, xml), source, xml)
        };
        if from_story.is_empty() {
            return;
        }
        let occurrences =
            crate::paragraph_identity::paragraph_occurrences(source).unwrap_or_default();
        let assigned = self.assignments.get(path);
        let id_of = |occurrence: &crate::paragraph_identity::ParagraphOccurrence| {
            assigned
                .and_then(|ids| ids.get(&occurrence.ordinal))
                .or(occurrence.para_id.as_ref())
                .cloned()
        };
        let mut source_ids: HashSet<String> = HashSet::new();
        let repeated: HashSet<String> = occurrences
            .iter()
            .filter_map(&id_of)
            .filter(|id| !source_ids.insert(id.clone()))
            .collect();
        let reported: Vec<&str> = from_story
            .iter()
            .map(String::as_str)
            .filter(|name| super::splice::reported_anywhere(name))
            .collect();
        let identified = source_ids.len() == occurrences.len();
        let mut written = HashMap::new();
        let mut unidentified: Vec<(String, std::ops::Range<usize>)> = Vec::new();
        for occurrence in crate::paragraph_identity::paragraph_occurrences(xml).unwrap_or_default()
        {
            let Some(span) = super::splice::paragraph_span(xml, &occurrence) else {
                continue;
            };
            match occurrence.para_id {
                Some(id) if source_ids.contains(&id) => {
                    written.insert(id, span);
                }
                _ if identified => {
                    let text =
                        super::splice::paragraph_text(&xml[span.clone()], 80).unwrap_or_default();
                    unidentified.push((text, span));
                }
                _ => {}
            }
        }
        let touched_set: HashSet<u32> = touched.iter().copied().collect();
        let mut inside_source = Vec::new();
        let mut inside_written = Vec::new();
        // One that an edit moved to another line is still there.
        let dropped_marks = super::splice::dropped_passage_marks(source, xml);
        let mut edited_marks = Vec::new();
        let mut paragraphs = Vec::new();
        for occurrence in &occurrences {
            let Some(was) = super::splice::paragraph_span(source, occurrence) else {
                continue;
            };
            let para_id = id_of(occurrence);
            let text = super::splice::paragraph_text(&source[was.clone()], 80).unwrap_or_default();
            let reassigned = para_id
                .as_ref()
                .filter(|id| {
                    !text.is_empty()
                        && !written.contains_key(*id)
                        && !touched_set.contains(&occurrence.ordinal)
                })
                .and_then(|_| unidentified.iter().position(|(same, _)| *same == text))
                .map(|at| unidentified.swap_remove(at).1);
            let now = para_id
                .as_ref()
                .and_then(|id| written.get(id).cloned())
                .or(reassigned);
            let now = now.as_ref();
            let touched = touched_set.contains(&occurrence.ordinal);
            if touched {
                inside_written.extend(now.cloned());
                inside_source.push(was.clone());
            }
            if now.is_none() && (touched || !identified) {
                continue;
            }
            if self.unplanned && para_id.as_ref().is_some_and(|id| repeated.contains(id)) {
                continue;
            }
            let was_xml = &source[was.clone()];
            let now_xml = now.map_or("", |now| &xml[now.clone()]);
            let lost = if touched {
                let mut marks = super::splice::dropped_passage_marks(was_xml, now_xml);
                marks.retain(|mark| dropped_marks.contains(mark));
                edited_marks.extend(marks.iter().copied());
                marks
            } else if self.unplanned {
                super::splice::dropped_from_paragraph(&reported, was_xml, now_xml)
            } else {
                super::splice::dropped_from_model(was_xml, now_xml)
            };
            if now.is_none() && text.is_empty() && lost == ["w:p"] {
                inside_source.push(was);
                continue;
            }
            if lost.is_empty() || paragraphs.len() == 200 {
                continue;
            }
            paragraphs.push(super::context::DroppedParagraph {
                ordinal: occurrence.ordinal,
                para_id: para_id.unwrap_or_default(),
                text,
                dropped: lost.into_iter().map(str::to_owned).collect(),
            });
        }
        let dropped = if self.unplanned {
            from_story
        } else {
            inside_written.extend(unidentified.into_iter().map(|(_, span)| span));
            let mut dropped = super::splice::dropped_from_model(
                &without_spans(source, inside_source),
                &without_spans(xml, inside_written),
            );
            for mark in edited_marks {
                if !dropped.contains(&mark) {
                    dropped.push(mark);
                }
            }
            if touched.is_empty() {
                dropped_names(dropped, source, xml)
            } else {
                dropped.into_iter().map(str::to_owned).collect()
            }
        };
        if dropped.is_empty() {
            return;
        }
        context.add_structure_dropped(super::context::DroppedStructure {
            part: path.to_owned(),
            dropped,
            paragraphs,
        });
    }

    /// Whether every short way to write `part` is refused.
    fn is_written_whole(
        &self,
        source: &str,
        serialized: &str,
        written: &super::context::RecordedParagraphs,
        part: &S13SplicedPart,
        assignments: &BTreeMap<u32, String>,
        patched: &BTreeMap<u32, String>,
    ) -> bool {
        use super::splice::{
            replace_story_part, splice_modeled_story_part, splice_source_direct, splice_story_part,
        };
        let comments = self.comments;
        let mut no = Vec::new();
        if splice_story_part(
            source,
            serialized,
            written,
            part,
            assignments,
            patched,
            &mut no,
            comments,
        )
        .is_some()
            || splice_source_direct(
                source,
                serialized,
                written,
                part,
                assignments,
                patched,
                &mut no,
            )
            .is_some()
        {
            return false;
        }
        if !part.table_patches.is_empty() || !part.replaced.is_empty() {
            return true;
        }
        let edited = !part.paragraph_patches.is_empty() || !part.legacy_paragraphs.is_empty();
        if edited
            && replace_story_part(
                source,
                serialized,
                written,
                part,
                assignments,
                patched,
                &mut no,
                comments,
            )
            .is_some()
        {
            return false;
        }
        let refused = |kind: &str| {
            let mut refused = part.legacy_paragraphs.iter();
            refused.any(|legacy| legacy.detail.starts_with(kind))
        };
        if self.is_written_again(source) || (!refused("tc:") && part.removed.is_empty()) {
            return true;
        }
        let mut modeled = part.clone();
        modeled.paragraph_patches.clear();
        modeled
            .legacy_paragraphs
            .retain(|legacy| legacy.detail.starts_with("tc:"));
        let mut reasons = Vec::new();
        let short = splice_modeled_story_part(
            source,
            serialized,
            written,
            &modeled,
            assignments,
            &mut reasons,
            comments,
            refused("key:pageBreak") || refused("key:columnBreak"),
        );
        short.filter(|_| reasons.is_empty()).is_none()
    }

    /// Whether a part that is written whole is written once more, by each paragraph's own marks.
    fn is_written_again(&self, source: &str) -> bool {
        self.comments.complete_changes() && source.contains("<w:comment")
    }

    /// Fails when a form field whose `w:ffData` cannot be replayed was not kept as source bytes.
    #[allow(clippy::too_many_arguments)]
    fn splice(
        &self,
        source: Option<&str>,
        part: &S13SplicedPart,
        assignments: &BTreeMap<u32, String>,
        strict: bool,
        keeps: bool,
        context: &mut SerializerContext,
        serialize: &dyn Fn(&mut SerializerContext) -> Result<String, ParseError>,
    ) -> Result<StoryWrite, WriteError> {
        let needs_retry = || source.filter(|xml| self.is_written_again(xml));
        let carried = &context.field_spans.carried;
        if !carried.is_empty()
            && needs_retry().is_some()
            && carried
                .iter()
                .any(|ordinal| !part.changed.contains(ordinal))
        {
            return Err(WriteError::RetryWithoutCompleteChanges);
        }
        if let Some(source) = source {
            context.begin_form_data_tokens(source);
        }
        let written =
            self.splice_written(source, part, assignments, strict, keeps, context, serialize);
        let deferred = context.end_form_data_tokens();
        let extra = self
            .comments
            .rewritten_outside_changes
            .is_some_and(Cell::take);
        let written = written?;
        if let Some(source) = needs_retry()
            && (written.whole
                || extra
                || changes_comment_references(source, &written.xml, self.comment_ids))
        {
            return Err(WriteError::RetryWithoutCompleteChanges);
        }
        super::paragraph::reject_form_data_tokens(&written.xml, &deferred)?;
        Ok(written)
    }

    #[allow(clippy::too_many_arguments)]
    fn splice_written(
        &self,
        source: Option<&str>,
        part: &S13SplicedPart,
        assignments: &BTreeMap<u32, String>,
        strict: bool,
        keeps: bool,
        context: &mut SerializerContext,
        serialize: &dyn Fn(&mut SerializerContext) -> Result<String, ParseError>,
    ) -> Result<StoryWrite, ParseError> {
        let mut patched = patched_paragraphs(source, part, context)?;
        let fronts = super::splice::fronts(part);
        let told = part.breaks.iter().flat_map(|told| &told.lines);
        let told: BTreeMap<u32, _> = told.map(|(at, gone, ahead)| (*at, (gone, ahead))).collect();
        let edited: Vec<u32> = patched.keys().copied().collect();
        for at in edited.into_iter().filter(|_| !told.is_empty()) {
            // Those that are gone are of the source it is written from.
            let source = fronts.get(&at).unwrap_or(&at);
            let gone = told
                .get(source)
                .map_or_else(Vec::new, |(gone, _)| (*gone).clone());
            let ahead = told
                .get(&at)
                .map_or_else(Vec::new, |(_, ahead)| (*ahead).clone());
            if gone.is_empty() && ahead.is_empty() {
                continue;
            }
            // One whose breaks the patch moved is written from the model.
            if let Some(line) = patched.remove(&at)
                && let Some(line) = super::splice::line_with_told_breaks(&line, &(at, gone, ahead))
            {
                patched.insert(at, line);
            }
        }
        if let (Some(source), Some(told), false) = (source, &part.breaks, fronts.is_empty()) {
            super::splice::close_with_own_breaks(source, &told.lines, &fronts, &mut patched);
        }
        let carried = &context.field_spans.carried;
        let extended = (!carried.is_empty()).then(|| {
            let mut part = part.clone();
            part.changed.extend(carried.iter().copied());
            crate::sort::sort(&mut part.changed);
            part.changed.dedup();
            part.paragraph_patches
                .retain(|patch| !carried.contains(&patch.ordinal));
            part.format_only
                .retain(|ordinal| !carried.contains(ordinal));
            patched.retain(|ordinal, _| !carried.contains(ordinal));
            part
        });
        let part = extended.as_ref().unwrap_or(part);
        let counted = |ordinal| {
            let told = part.breaks.as_ref();
            told.is_none_or(|told| told.counted.contains(&ordinal))
        };
        let model_only = part.table_patches.is_empty()
            && part.legacy_paragraphs.iter().any(|legacy| {
                legacy.detail.starts_with("marker:")
                    || counted(legacy.ordinal)
                        && (legacy.detail.starts_with("key:pageBreak")
                            || legacy.detail.starts_with("key:columnBreak"))
            });
        let token_prefix = source
            .filter(|source| super::permissions::has_markers(source))
            .map(super::permissions::token_prefix);
        let is_document = part.part == "word/document.xml";
        let unpatched: Vec<u32> = part
            .changed
            .iter()
            .copied()
            .filter(|ordinal| model_only || !patched.contains_key(ordinal))
            .collect();
        let record = |context: &mut SerializerContext| {
            context.begin_splice(part.paragraphs.iter().copied(), token_prefix.clone());
            if !self.strict
                && is_document
                && self.spliced.contains_key("word/document.xml")
                && source.is_some()
            {
                context.record_sections(unpatched.iter().copied());
            }
            let serialized = serialize(context);
            let written = context.end_splice();
            serialized.map(|serialized| (serialized, written))
        };
        // The state a whole write starts from when the short save is refused below.
        let before = source
            .filter(|source| is_document && super::code_spans::may_span(source))
            .map(|_| context.clone());
        let (mut serialized, written) = record(context)?;
        let (Some(source), Some(mut written)) = (source, written) else {
            if strict {
                return Err(save_error("section splice source unavailable"));
            }
            for &ordinal in patched.keys() {
                count_replace(
                    context,
                    &part.part,
                    ordinal,
                    "ambiguous: story recording unavailable",
                )?;
            }
            return Ok(StoryWrite {
                xml: serialized,
                spliced: false,
                whole: true,
                modeled: false,
            });
        };
        written.fronts = super::splice::fronts(part);
        // The whole text once more, for when the short save is refused.
        let record_whole = |context: &mut SerializerContext, before| {
            *context = before;
            context.field_spans.whole = true;
            let (mut whole, written) = record(context)?;
            if let Some(mut written) = written {
                written.fronts = super::splice::fronts(part);
                let mut unused = BTreeMap::new();
                super::permissions::keep(source, part, &mut written, &mut whole, &mut unused);
                super::paragraph_settings::keep(source, &mut written, &mut whole);
                super::unread::keep(source, part, &mut written, &mut whole);
            }
            Ok::<_, ParseError>(whole)
        };
        super::permissions::keep(source, part, &mut written, &mut serialized, &mut patched);
        super::paragraph_settings::keep(source, &mut written, &mut serialized);
        super::unread::keep(source, part, &mut written, &mut serialized);
        super::field_changes::put_back(source, part, &mut written, &mut serialized);
        if context.keeps_picture {
            super::watermark::keep(source, part, &mut written, &mut patched);
        }
        let formatting_alone = keeps && super::splice::format_only_part(part);
        // A patch is made without the marks of a reply, which only the model holds.
        let source_ids = OnceCell::new();
        let mut unplaced = Vec::new();
        let patches_used = !model_only || formatting_alone;
        for (ordinal, patch) in patched.iter_mut().filter(|_| patches_used) {
            let model = written.written.get(ordinal).map_or("", String::as_str);
            let ids = || source_ids.get_or_init(|| super::splice::comment_ids(source));
            let with = match super::splice::with_new_comments(ids, model, patch) {
                Some(Cow::Borrowed(_)) => continue,
                Some(Cow::Owned(with)) => Some(with),
                None => None,
            };
            if let Some(with) = with {
                *patch = with;
                continue;
            }
            let lost = [
                "w:commentRangeStart",
                "w:commentRangeEnd",
                "w:commentReference",
            ];
            unplaced.push(super::context::DroppedParagraph {
                ordinal: *ordinal,
                para_id: assignments.get(ordinal).cloned().unwrap_or_default(),
                text: super::splice::paragraph_text(patch, 80).unwrap_or_default(),
                dropped: lost.map(str::to_owned).to_vec(),
            });
        }
        if !written.conflict && !part.replaced.is_empty() {
            written.conflict =
                super::splice::bind_cells(source, &serialized, part, &mut written).is_none();
        }
        if strict && written.conflict {
            return Err(save_error("section splice conflict"));
        }
        // A line that took over a like field is no reason to copy the others: where the part would
        // be written whole without it, it is.
        let plain = untold(part).filter(|plain| {
            !strict
                && !written.conflict
                && !model_only
                && self.is_written_whole(
                    source,
                    &serialized,
                    &written,
                    plain,
                    assignments,
                    &patched,
                )
        });
        let part = plain.as_ref().unwrap_or(part);
        let empty = BTreeMap::new();
        let original = part;
        let mut model_part;
        let (part, patches) = if model_only {
            model_part = part.clone();
            model_part.paragraph_patches.clear();
            model_part.legacy_paragraphs.clear();
            (&model_part, &empty)
        } else {
            (part, &patched)
        };
        let mut reasons = Vec::new();
        let spliced = if written.conflict {
            None
        } else if strict {
            super::splice::splice_section_story_part(
                source,
                &serialized,
                &written,
                part,
                assignments,
                patches,
                &mut reasons,
                self.comments,
            )
        } else {
            super::splice::splice_story_part(
                source,
                &serialized,
                &written,
                part,
                assignments,
                patches,
                &mut reasons,
                self.comments,
            )
            .or_else(|| {
                reasons.clear();
                super::splice::splice_source_direct(
                    source,
                    &serialized,
                    &written,
                    part,
                    assignments,
                    patches,
                    &mut reasons,
                )
            })
        };
        let part = original;
        let joined = |xml: String| {
            super::permissions::marks_at_joints(source, part, &written, &xml).unwrap_or(xml)
        };
        let kept = KeptSource::new(source);
        if let Some(spliced) = spliced {
            for paragraph in unplaced.into_iter().filter(|_| !model_only) {
                context.add_dropped_paragraph(&part.part, paragraph);
            }
            for reason in reasons {
                if let Some((ordinal, dropped)) = super::splice::parse_kept_reason(&reason) {
                    patched.remove(&ordinal);
                    record_kept(
                        context,
                        &kept,
                        &part.part,
                        Some(assignments),
                        ordinal,
                        "paragraph",
                        dropped,
                    );
                } else {
                    count_replace(context, &part.part, 0, &reason)?;
                }
            }
            if !model_only && !patched.is_empty() {
                context
                    .patched_paragraphs
                    .insert(part.part.clone(), patched.into_keys().collect());
            }
            return Ok(StoryWrite {
                xml: if part.table_patches.is_empty() {
                    joined(spliced)
                } else {
                    spliced
                },
                spliced: true,
                whole: false,
                modeled: false,
            });
        }
        if strict && !formatting_alone {
            return Err(save_error("unsafe section paragraph splice"));
        }
        if !part.table_patches.is_empty() || !part.replaced.is_empty() {
            let rows = part.table_patches.iter();
            if rows.clone().all(|table| table.row_plan)
                && let Some(before) = before
            {
                serialized = record_whole(context, before)?;
            }
            return Ok(StoryWrite {
                xml: serialized,
                spliced: false,
                whole: true,
                modeled: false,
            });
        }
        reasons.clear();
        let replaced = ((!part.paragraph_patches.is_empty() || !part.legacy_paragraphs.is_empty())
            && (!model_only || formatting_alone))
            .then(|| {
                super::splice::replace_story_part(
                    source,
                    &serialized,
                    &written,
                    part,
                    assignments,
                    &patched,
                    &mut reasons,
                    self.comments,
                )
            })
            .flatten()
            .and_then(|xml| {
                if strict {
                    super::section_patch::restore_sections(source, &serialized, &xml, &written)
                } else {
                    Some(xml)
                }
            });
        if let Some(replaced) = replaced {
            for paragraph in unplaced {
                context.add_dropped_paragraph(&part.part, paragraph);
            }
            for reason in &reasons {
                if let Some((ordinal, dropped)) = super::splice::parse_kept_reason(reason) {
                    patched.remove(&ordinal);
                    record_kept(
                        context,
                        &kept,
                        &part.part,
                        Some(assignments),
                        ordinal,
                        "paragraph",
                        dropped,
                    );
                }
            }
            if !model_only && !patched.is_empty() {
                context
                    .patched_paragraphs
                    .insert(part.part.clone(), patched.into_keys().collect());
            }
            return Ok(StoryWrite {
                xml: joined(replaced),
                spliced: false,
                whole: false,
                modeled: false,
            });
        }
        let dropped = dropped_names(
            dropped_by_formatting(source, &serialized),
            source,
            &serialized,
        );
        // A break that went is more than formatting.
        let told = part.breaks.as_ref();
        let told = told.is_some_and(|told| !told.lines.is_empty());
        if formatting_alone && !told && !dropped.is_empty() {
            for &ordinal in &part.changed {
                record_kept(
                    context,
                    &kept,
                    &part.part,
                    Some(assignments),
                    ordinal,
                    "part",
                    dropped.clone(),
                );
            }
            return Ok(StoryWrite {
                xml: source.to_owned(),
                spliced: false,
                whole: false,
                modeled: false,
            });
        }
        if strict {
            return Err(save_error("unsafe section paragraph splice"));
        }
        // Everything is written from the model below. A paragraph whose changes were decided, and
        // one that went with them, holds whole fields, which are no reason to write the paragraphs
        // around it too. Not where this would leave an edit out. Where a break has moved, the
        // result holds it elsewhere than the whole write does and is not taken.
        let refused = |kind: &str| {
            let mut refused = part.legacy_paragraphs.iter();
            refused.any(|legacy| legacy.detail.starts_with(kind))
        };
        if !written.conflict
            && !self.is_written_again(source)
            && (refused("tc:") || !part.removed.is_empty())
        {
            let mut modeled = part.clone();
            modeled.paragraph_patches.clear();
            modeled
                .legacy_paragraphs
                .retain(|legacy| legacy.detail.starts_with("tc:"));
            reasons.clear();
            let short = super::splice::splice_modeled_story_part(
                source,
                &serialized,
                &written,
                &modeled,
                assignments,
                &mut reasons,
                self.comments,
                refused("key:pageBreak") || refused("key:columnBreak"),
            );
            if let Some(xml) = short.filter(|_| reasons.is_empty()) {
                return Ok(StoryWrite {
                    xml: joined(xml),
                    spliced: true,
                    whole: false,
                    modeled: true,
                });
            }
        }
        if let Some(before) = before {
            serialized = record_whole(context, before)?;
        }
        for &ordinal in patched.keys() {
            count_replace(
                context,
                &part.part,
                ordinal,
                "ambiguous: story splice admission",
            )?;
        }
        Ok(StoryWrite {
            xml: serialized,
            spliced: false,
            whole: true,
            modeled: false,
        })
    }
}

/// The ordinals of the paragraphs `part` removed or changed beyond their run formatting.
fn edited(part: &S13SplicedPart) -> Vec<u32> {
    let format_only: HashSet<u32> = part.format_only.iter().copied().collect();
    part.changed
        .iter()
        .filter(|ordinal| !format_only.contains(*ordinal))
        .chain(&part.removed)
        .copied()
        .collect()
}

/// `xml` without `spans`, of which one may hold another.
fn without_spans(xml: &str, mut spans: Vec<std::ops::Range<usize>>) -> String {
    crate::sort::sort_by_key(&mut spans, &|span| span.start);
    let mut kept = String::with_capacity(xml.len());
    let mut at = 0;
    for span in spans {
        if span.start >= at {
            kept.push_str(&xml[at..span.start]);
        }
        at = at.max(span.end);
    }
    kept.push_str(&xml[at..]);
    kept
}

/// The detail of a line that is written from the model only for a like field it took over.
pub const TAKEN_OVER: &str = "field: the words of another paragraph";

/// `part` as it is without the lines that are written only for a like field they took over.
fn untold(part: &S13SplicedPart) -> Option<S13SplicedPart> {
    let told = part.legacy_paragraphs.iter();
    let told = told.filter(|legacy| legacy.detail == TAKEN_OVER);
    let told: HashSet<u32> = told.map(|legacy| legacy.ordinal).collect();
    (!told.is_empty()).then(|| {
        let mut plain = part.clone();
        plain
            .legacy_paragraphs
            .retain(|legacy| legacy.detail != TAKEN_OVER);
        plain.changed.retain(|ordinal| !told.contains(ordinal));
        plain
    })
}

/// The names in `dropped` and those of the elements a whole write of a part would lose outside
/// its paragraphs.
fn dropped_names(dropped: Vec<&str>, source: &str, written: &str) -> Vec<String> {
    let mut dropped: Vec<String> = dropped.into_iter().map(str::to_owned).collect();
    for name in super::splice::dropped_outside_paragraphs(source, written) {
        if !dropped.contains(&name) {
            dropped.push(name);
        }
    }
    dropped
}

/// A part's source XML, its paragraphs read once for the kept paragraphs a save describes.
struct KeptSource<'x> {
    xml: &'x str,
    occurrences: OnceCell<Vec<crate::paragraph_identity::ParagraphOccurrence>>,
}

impl<'x> KeptSource<'x> {
    fn new(xml: &'x str) -> Self {
        Self {
            xml,
            occurrences: OnceCell::new(),
        }
    }
}

/// Counts a paragraph of `part` kept as its source and, for the first few, what it was and why.
fn record_kept(
    context: &mut SerializerContext,
    source: &KeptSource<'_>,
    part: &str,
    assignments: Option<&BTreeMap<u32, String>>,
    ordinal: u32,
    scope: &'static str,
    dropped: Vec<String>,
) {
    context.count_kept_unchanged(part);
    if !context.wants_kept_paragraph(part) {
        return;
    }
    let KeptSource { xml, occurrences } = source;
    let occurrence = occurrences
        .get_or_init(|| crate::paragraph_identity::paragraph_occurrences(xml).unwrap_or_default())
        .get(ordinal as usize);
    let text = occurrence
        .and_then(|occurrence| super::splice::paragraph_span(xml, occurrence))
        .and_then(|span| super::splice::paragraph_text(&xml[span], 80))
        .unwrap_or_default();
    context.add_kept_paragraph(super::context::KeptParagraph {
        part: part.to_owned(),
        ordinal,
        para_id: assignments
            .and_then(|assignments| assignments.get(&ordinal))
            .cloned()
            .or_else(|| occurrence.and_then(|occurrence| occurrence.para_id.clone())),
        text,
        scope: scope.to_owned(),
        dropped,
    });
}

fn serialize_header_footer_parts(
    headers: &[(String, HeaderFooter)],
    footers: &[(String, HeaderFooter)],
    relationships: &IndexMap<String, Relationship>,
    package: &mut Package,
    context: &mut SerializerContext,
    stories: &StoryParts,
    opened_watermarks: &[(String, Option<Watermark>)],
) -> Result<(), WriteError> {
    for (entries, relationship_type) in [
        (headers, relationship_types::HEADER),
        (footers, relationship_types::FOOTER),
    ] {
        for (relationship_id, story) in entries {
            let Some(relationship) =
                written_story_relationship(relationships, relationship_id, relationship_type)
            else {
                continue;
            };
            let path = resolve_relative_path(&package.document_path, &relationship.target)?;
            let source_path = package.resolve_path(&path);
            let source = package
                .original_bytes(source_path)
                .and_then(|bytes| std::str::from_utf8(bytes).ok());
            let header = source.filter(|_| relationship_type == relationship_types::HEADER);
            let had = header.and_then(|header| {
                match opened_watermarks
                    .iter()
                    .find(|(id, _)| id == relationship_id)
                {
                    Some((_, opened)) => opened.clone().filter(is_text),
                    None => text_watermark_of(header),
                }
            });
            if let Some(source) = source {
                context.field_spans = FieldSpans::from_part(
                    source,
                    source_path,
                    &story.content,
                    stories.spliced.get(source_path).copied(),
                    |_, _| true,
                );
            }
            let named = story.watermark.as_ref().filter(|mark| is_text(mark));
            let serialize = |context: &mut SerializerContext| {
                serialize_header_footer_over(story, had.as_ref(), context)
            };
            context.keeps_picture =
                header.is_some_and(|header| names_picture_of(story.watermark.as_ref(), header));
            // Paragraphs spliced into the source would leave its watermark in place.
            let xml = if header.is_some() && named != had.as_ref() {
                stories.write_anew(package, &path, context, serialize)
            } else {
                stories.write(package, &path, context, serialize)
            };
            context.keeps_picture = false;
            context.field_spans = FieldSpans::default();
            package.set_text(path, xml?);
        }
    }
    Ok(())
}

/// The ids of the relationships in `xml`, in either kind of quotes and under any prefix.
fn listed_relationship_ids(xml: &str) -> HashSet<String> {
    use crate::paragraph_identity::{attribute, tags, unescaped};

    tags(xml)
        .unwrap_or_default()
        .iter()
        .filter(|tag| !tag.end && tag.name.rsplit(':').next() == Some("Relationship"))
        .filter_map(|tag| unescaped(xml, attribute(tag, "Id")?))
        .collect()
}

fn ensure_header_footer_parts(
    relationships: &IndexMap<String, Relationship>,
    package: &mut Package,
) -> Result<(), ParseError> {
    let mut parts = Vec::new();
    for (relationship_id, relationship) in relationships {
        if relationship.target_mode == Some(TargetMode::External) {
            continue;
        }
        let content_type = match relationship.relationship_type.as_str() {
            relationship_types::HEADER => HEADER_CONTENT_TYPE,
            relationship_types::FOOTER => FOOTER_CONTENT_TYPE,
            _ => continue,
        };
        let path = resolve_relative_path(&package.document_path, &relationship.target)?;
        if !package.contains(&path) {
            continue;
        }
        parts.push((
            relationship_id.as_str(),
            relationship.relationship_type.as_str(),
            relationship.target.clone(),
            content_type,
        ));
    }
    if parts.is_empty() {
        return Ok(());
    }

    if let Some(mut content_types) = package.text("[Content_Types].xml") {
        let mut changed = false;
        for (_, _, target, content_type) in &parts {
            let part_name = format!(
                "/{}",
                resolve_relative_path(&package.document_path, target)?
            );
            if !content_types.contains(&format!("PartName=\"{part_name}\"")) {
                let entry =
                    format!("<Override PartName=\"{part_name}\" ContentType=\"{content_type}\"/>");
                if let Some(updated) = append_before(&content_types, "</Types>", &entry) {
                    content_types = updated;
                    changed = true;
                }
            }
        }
        if changed {
            package.set_text("[Content_Types].xml", content_types);
        }
    }

    let path = "word/_rels/document.xml.rels";
    let mut relationships = read_rels_or_stub(package, path)?;
    let listed = listed_relationship_ids(&relationships.xml);
    for (relationship_id, relationship_type, target, _) in parts {
        if listed.contains(relationship_id)
            || relationships.xml_contains(&format!("Id=\"{relationship_id}\""))
        {
            continue;
        }
        relationships.push_new(relationship_id.to_owned(), relationship_type, target, None);
    }
    if let Some(updated) = relationships.serialize() {
        package.set_text(path, updated);
    }
    Ok(())
}

fn ensure_numbering_part(
    numbering: Option<&NumberingDefinitions>,
    package: &mut Package,
) -> Result<(), ParseError> {
    let Some(numbering) = numbering else {
        return Ok(());
    };
    if numbering.abstract_nums.is_empty() && numbering.nums.is_empty() {
        return Ok(());
    }
    if package.contains("word/numbering.xml") {
        return Ok(());
    }
    package.set_text("word/numbering.xml", serialize_numbering_xml(numbering));

    if let Some(content_types) = package.text("[Content_Types].xml")
        && !content_types.contains("PartName=\"/word/numbering.xml\"")
    {
        let entry = format!(
            "<Override PartName=\"/word/numbering.xml\" ContentType=\"{NUMBERING_CONTENT_TYPE}\"/>"
        );
        if let Some(updated) = append_before(&content_types, "</Types>", &entry) {
            package.set_text("[Content_Types].xml", updated);
        }
    }

    let path = "word/_rels/document.xml.rels";
    let mut relationships = read_rels_or_stub(package, path)?;
    if !relationships.xml_contains("Target=\"numbering.xml\"") {
        let relationship_id = relationships.free_id(package, path);
        relationships.push_new(
            relationship_id,
            relationship_types::NUMBERING,
            "numbering.xml".to_owned(),
            None,
        );
        if let Some(updated) = relationships.serialize() {
            package.set_text(path, updated);
        }
    }
    Ok(())
}

/// Switches different even pages in the settings part, which is added when missing; `false` when
/// that part cannot be edited.
fn write_even_and_odd(on: bool, package: &mut Package) -> bool {
    use super::settings_patch::{new_settings, set_even_and_odd};

    let related = part_links::related_part(
        &document_relationships(package),
        &package.document_path,
        "/relationships/settings",
        package.paths(),
    );
    let linked = related.is_some();
    let path = related.unwrap_or_else(|| part_links::spelled("word/settings.xml", package.paths()));
    let missing = !package.contains(&path);
    if missing && !on {
        return true;
    }
    let created = new_settings();
    let source = match package.bytes(&path) {
        Some(bytes) => std::str::from_utf8(bytes).unwrap_or_default(),
        None => &created,
    };
    let Some(updated) = set_even_and_odd(source, on) else {
        return false;
    };
    if updated == source {
        return true;
    }
    package.set_text(path.clone(), updated);
    if missing || !linked {
        relate_part(
            &path,
            relationship_types::SETTINGS,
            SETTINGS_CONTENT_TYPE,
            None,
            package,
        );
    }
    true
}

/// Adds the content type and relationship of a new notes part, and lists its separators in the
/// settings.
fn relate_notes_part(
    kind: &NoteKind,
    separators: &[f64],
    relationships: &IndexMap<String, Relationship>,
    package: &mut Package,
) {
    let id = relationships
        .iter()
        .find(|(_, relationship)| relationship.relationship_type == kind.relationship)
        .map(|(id, _)| id.as_str());
    relate_part(kind.path, kind.relationship, kind.content_type, id, package);
    if let Some(settings) = part_links::related_part(
        &document_relationships(package),
        &package.document_path,
        "/relationships/settings",
        package.paths(),
    ) && let Some(updated) = package
        .text(&settings)
        .and_then(|xml| settings_with_separators(&xml, separators, kind))
    {
        package.set_text(settings, updated);
    }
}

/// Defines the styles of note text and numbers that this save starts to use.
fn ensure_note_styles(kind: &NoteKind, package: &mut Package) {
    let document = package.document_path.clone();
    let parts = [document.as_str(), kind.path];
    let holds = |bytes: Option<&[u8]>, value: &str| {
        bytes.is_some_and(|bytes| find_bytes(bytes, 0, value.as_bytes()).is_some())
    };
    let used = |id: &str| {
        let value = format!("\"{id}\"");
        parts.iter().any(|part| {
            holds(package.bytes(part), &value) && !holds(package.original_bytes(part), &value)
        })
    };
    let related = part_links::related_part(
        &document_relationships(package),
        &package.document_path,
        "/relationships/styles",
        package.paths(),
    );
    let linked = related.is_some();
    let path = related.unwrap_or_else(|| part_links::spelled("word/styles.xml", package.paths()));
    let source = package.text(&path).unwrap_or_else(|| {
        format!("<?xml version=\"1.0\" encoding=\"UTF-8\" standalone=\"yes\"?>\n<w:styles xmlns:w=\"{}\"></w:styles>", namespaces::W)
    });
    let Some(updated) = styles_with_note_styles(&source, kind, used) else {
        return;
    };
    package.set_text(path.clone(), updated);
    if !linked {
        relate_part(
            &path,
            relationship_types::STYLES,
            STYLES_CONTENT_TYPE,
            None,
            package,
        );
    }
}

fn document_relationships(package: &Package) -> String {
    package
        .text(&package.document_relationships_path)
        .unwrap_or_else(|| EMPTY_RELS_XML.to_owned())
}

/// Adds the content type of a part and its relationship from the main document, named `id` when
/// that is free, unless the package has them.
fn relate_part(
    path: &str,
    relationship_type: &str,
    content_type: &str,
    id: Option<&str>,
    package: &mut Package,
) {
    if let Some(updated) = package
        .text("[Content_Types].xml")
        .and_then(|xml| part_links::with_content_type(&xml, path, content_type))
    {
        package.set_text("[Content_Types].xml", updated);
    }
    let xml = document_relationships(package);
    let document = &package.document_path;
    if part_links::related_part(&xml, document, relationship_type, package.paths()).is_none()
        && let named = package.bytes(document).into_iter()
        && let named = named.flat_map(quoted_id_numbers).max().unwrap_or(0)
        && let Some(updated) =
            part_links::with_relationship(&xml, document, path, relationship_type, id, named)
    {
        package.set_text(package.document_relationships_path.clone(), updated);
    }
}

struct WrittenComments {
    xml: String,
    infos: Vec<super::parts::CommentParaInfo>,
    companions: Option<Vec<(String, String)>>,
    /// Whether the comments nobody changed are the source's bytes.
    from_source: bool,
    nested_bookmarks: bool,
}

fn write_comments(
    comments: &[Comment],
    package: &Package,
    context: &mut SerializerContext,
    seed: &str,
    allow_source_splice: bool,
) -> Result<WrittenComments, ParseError> {
    let mut restored;
    let comments = if comments
        .iter()
        .any(|comment| comment.block_content.is_empty())
    {
        restored = comments.to_vec();
        let original = super::comment_splice::source_comments(package.original, seed)?;
        for comment in &mut restored {
            if comment.block_content.is_empty()
                && let Some(source) = original.iter().find(|source| source.id == comment.id)
                && source
                    .block_content
                    .iter()
                    .any(crate::block::contains_bookmark_block)
            {
                comment.block_content.clone_from(&source.block_content);
            }
        }
        restored.as_slice()
    } else {
        comments
    };
    let source_context = allow_source_splice
        .then(|| package.original_bytes(COMMENTS_PART))
        .flatten()
        .map(|source| (source, context.clone()));
    let (mut comments_xml, mut infos) =
        super::parts::serialize_comments_projection(comments, context)?;
    let mut spliced_companions = None;
    let mut spliced_source = false;
    if let Some((source, source_context)) = source_context {
        let original_infos = infos.clone();
        match super::comment_splice::splice_comments(
            source,
            package.original,
            seed,
            comments,
            &comments_xml,
            &mut infos,
            source_context,
        ) {
            Ok(spliced) => {
                comments_xml = spliced.xml;
                spliced_companions = spliced.companions;
                spliced_source = true;
            }
            Err(_) => infos = original_infos,
        }
    }
    Ok(WrittenComments {
        xml: comments_xml,
        infos,
        companions: spliced_companions,
        from_source: spliced_source,
        nested_bookmarks: comments.iter().any(super::parts::has_nested_bookmarks),
    })
}

fn serialize_comment_parts(
    document: &DocumentBody,
    package: &mut Package,
    context: &mut SerializerContext,
    seed: &str,
    allow_source_splice: bool,
) -> Result<(), ParseError> {
    let Some(comments) = document.comments.as_ref() else {
        return Ok(());
    };
    if comments.is_empty() && !package.contains(COMMENTS_PART) {
        return Ok(());
    }
    let before =
        (allow_source_splice && crate::xml::reads_fields_in_changes()).then(|| context.clone());
    let mut written = write_comments(comments, package, context, seed, allow_source_splice)?;
    // An application can hand over comments it read itself, without the fields inside changes.
    if !written.from_source
        && let Some(mut other) = before
    {
        let earlier = crate::xml::with_fields_in_changes(false, || {
            write_comments(comments, package, &mut other, seed, allow_source_splice)
        });
        if let Ok(earlier) = earlier
            && earlier.from_source
        {
            written = earlier;
            *context = other;
        }
    }
    if !written.from_source && written.nested_bookmarks {
        return Err(super::parts::nested_comment_bookmarks());
    }
    package.set_text("word/comments.xml", written.xml);

    let infos = written.infos;
    let companions = written.companions.unwrap_or_else(|| {
        vec![
            (
                "word/commentsExtended.xml".to_owned(),
                serialize_comments_extended_part(&infos),
            ),
            (
                "word/commentsIds.xml".to_owned(),
                serialize_comments_ids_part(&infos),
            ),
            (
                "word/commentsExtensible.xml".to_owned(),
                serialize_comments_extensible_part(&infos, comments),
            ),
        ]
    });
    for (path, xml) in companions {
        if !xml.is_empty() {
            package.set_text(path, xml);
        }
    }
    ensure_comment_parts(package)?;
    Ok(())
}

fn ensure_comment_parts(package: &mut Package) -> Result<(), ParseError> {
    let parts = [
        (
            "/word/comments.xml",
            COMMENTS_CONTENT_TYPE,
            "comments.xml",
            relationship_types::COMMENTS,
        ),
        (
            "/word/commentsExtended.xml",
            COMMENTS_EXTENDED_CONTENT_TYPE,
            "commentsExtended.xml",
            relationship_types::COMMENTS_EXTENDED,
        ),
        (
            "/word/commentsIds.xml",
            COMMENTS_IDS_CONTENT_TYPE,
            "commentsIds.xml",
            relationship_types::COMMENTS_IDS,
        ),
        (
            "/word/commentsExtensible.xml",
            COMMENTS_EXTENSIBLE_CONTENT_TYPE,
            "commentsExtensible.xml",
            relationship_types::COMMENTS_EXTENSIBLE,
        ),
    ];

    if let Some(mut content_types) = package.text("[Content_Types].xml") {
        let mut changed = false;
        for (part_name, content_type, _, _) in parts {
            if !package.contains(part_name.trim_start_matches('/'))
                || content_types.contains(part_name)
            {
                continue;
            }
            let entry =
                format!("<Override PartName=\"{part_name}\" ContentType=\"{content_type}\"/>");
            if let Some(updated) = append_before(&content_types, "</Types>", &entry) {
                content_types = updated;
                changed = true;
            }
        }
        if changed {
            package.set_text("[Content_Types].xml", content_types);
        }
    }

    let path = "word/_rels/document.xml.rels";
    let Some(bytes) = package.bytes(path) else {
        return Ok(());
    };
    let mut relationships =
        RelationshipsIndex::parse(bytes, false, || package.original_bytes(path))?;
    for (part_name, _, target, relationship_type) in parts {
        if !package.contains(part_name.trim_start_matches('/'))
            || relationships.xml_contains(target)
        {
            continue;
        }
        let relationship_id = relationships.free_id(package, path);
        relationships.push_new(relationship_id, relationship_type, target.to_owned(), None);
    }
    if let Some(updated) = relationships.serialize() {
        package.set_text(path, updated);
    }
    Ok(())
}

fn read_rels_or_stub(package: &Package, path: &str) -> Result<RelationshipsIndex, ParseError> {
    let bytes = package.bytes(path).unwrap_or(EMPTY_RELS_XML.as_bytes());
    RelationshipsIndex::parse(bytes, true, || package.original_bytes(path))
}

fn utf8_relationships(bytes: &[u8]) -> bool {
    use quick_xml::events::Event;

    if !crate::settings::is_valid_utf8_xml_text(bytes) {
        return false;
    }
    let mut reader = quick_xml::Reader::from_reader(bytes);
    reader.config_mut().trim_text(true);
    let mut declared = false;
    loop {
        match reader.read_event() {
            Ok(Event::Decl(decl)) if !declared => {
                declared = true;
                if let Some(encoding) = decl.encoding()
                    && !encoding.is_ok_and(|name| {
                        name.eq_ignore_ascii_case(b"utf-8") || name.eq_ignore_ascii_case(b"utf8")
                    })
                {
                    return false;
                }
            }
            Ok(Event::Comment(_) | Event::PI(_)) => {}
            Ok(Event::Start(_) | Event::Empty(_)) => return true,
            _ => return false,
        }
    }
}

/// `xml` with its elements in the default namespace, when its root has a prefix.
fn without_root_prefix(xml: &str) -> Option<String> {
    let (before, _) = xml.split_once(":Relationships")?;
    let prefix = before.rsplit_once('<')?.1;
    let named = !prefix.is_empty() && !prefix.contains(|c: char| c == '/' || c.is_whitespace());
    (named && !xml.contains("xmlns=")).then(|| {
        xml.replace(&format!("<{prefix}:"), "<")
            .replace(&format!("</{prefix}:"), "</")
            .replace(&format!("xmlns:{prefix}="), "xmlns=")
    })
}

fn normalize_relationships_root(xml: &str) -> String {
    let Some(start) = xml.find("<Relationships") else {
        return xml.to_owned();
    };
    let Some(end) = find_tag_end(xml.as_bytes(), start) else {
        return xml.to_owned();
    };
    let tag = &xml[start..=end];
    if !is_self_closing(tag.as_bytes()) {
        return xml.to_owned();
    }
    let mut opening = tag[..tag.len() - 1].trim_end().to_owned();
    opening.pop();
    opening.push('>');
    let replacement = format!("{opening}</Relationships>");
    let mut normalized = String::with_capacity(xml.len() + replacement.len() - tag.len());
    normalized.push_str(&xml[..start]);
    normalized.push_str(&replacement);
    normalized.push_str(&xml[end + 1..]);
    normalized
}

fn append_before(xml: &str, closing: &str, value: &str) -> Option<String> {
    let offset = xml.find(closing)?;
    let mut updated = String::with_capacity(xml.len() + value.len());
    updated.push_str(&xml[..offset]);
    updated.push_str(value);
    updated.push_str(&xml[offset..]);
    Some(updated)
}

fn opaque_relationship_references(xml: &str) -> Vec<&str> {
    const RELATIONSHIP_URIS: &[&str] =
        &["http://schemas.openxmlformats.org/officeDocument/2006/relationships"];
    let prefix = declared_prefix(xml, RELATIONSHIP_URIS, "r");
    let mut references = Vec::new();
    for name in ["embed", "id"] {
        for quote in ['"', '\''] {
            let marker = format!("{prefix}:{name}={quote}");
            let mut cursor = 0usize;
            while cursor < xml.len() {
                let Some(relative) = xml[cursor..].find(&marker) else {
                    break;
                };
                let at = cursor + relative;
                let preceded = at > 0
                    && matches!(
                        xml.as_bytes()[at - 1],
                        b'A'..=b'Z' | b'a'..=b'z' | b'0'..=b'9' | b'_' | b'.' | b'-' | b':'
                    );
                let start = at + marker.len();
                let end = start + xml[start..].find(quote).unwrap_or(xml.len() - start);
                if end > start && !preceded {
                    references.push(&xml[start..end]);
                }
                cursor = end + 1;
            }
        }
    }
    references
}

fn visit_opaque_drawings(blocks: &[BlockContent], visit: &mut impl FnMut(&str)) {
    fn visit_run(run: &Run, visit: &mut impl FnMut(&str)) {
        for content in &run.content {
            if let RunContent::OpaqueDrawing { xml, .. } = content {
                visit(xml);
            }
        }
    }
    fn visit_inline(node: &InlineNode, visit: &mut impl FnMut(&str)) {
        match node {
            InlineNode::Run(run) => visit_run(run, visit),
            InlineNode::Hyperlink(link) => {
                for child in written_link_children(link, Within::default()) {
                    if let InlineNode::SimpleField(field) = child {
                        for run in &field.content {
                            visit_run(run, visit);
                        }
                    } else {
                        visit_inline(child, visit);
                    }
                }
            }
            _ => {}
        }
    }
    for block in blocks {
        match block {
            BlockContent::Paragraph(paragraph) => {
                for content in &paragraph.content {
                    match content {
                        ParagraphContent::Inline(node) => visit_inline(node, visit),
                        ParagraphContent::Tracked(tracked) => {
                            for inline in &tracked.content {
                                visit_inline(inline, visit);
                            }
                        }
                        _ => {}
                    }
                }
            }
            BlockContent::Table(table) => {
                for row in &table.rows {
                    for cell in &row.cells {
                        visit_opaque_drawings(&cell.content, visit);
                    }
                }
            }
            _ => {}
        }
    }
}

fn warn_about_dangling_opaque_refs(
    blocks: &[BlockContent],
    rels_xml: &str,
    rels_path: &str,
    context: &mut SerializerContext,
) {
    let mut reported = HashSet::new();
    visit_opaque_drawings(blocks, &mut |xml| {
        for id in opaque_relationship_references(xml) {
            if rels_xml.contains(&format!("Id=\"{id}\""))
                || rels_xml.contains(&format!("Id='{id}'"))
                || !reported.insert(id.to_owned())
            {
                continue;
            }
            context.warn(format!(
                "opaque drawing references relationship {id:?} absent from {rels_path}; keeping the markup verbatim"
            ));
        }
    });
}

fn find_max_relationship_id(xml: &str) -> (u64, bool) {
    let mut maximum = 0u64;
    let mut multibyte = false;
    let mut cursor = 0usize;
    while let Some(relative) = xml[cursor..].find("Id=\"rId") {
        let start = cursor + relative + 7;
        let digits: String = xml[start..]
            .chars()
            .take_while(char::is_ascii_digit)
            .collect();
        if let Ok(value) = digits.parse::<u64>() {
            maximum = maximum.max(value);
        }
        cursor = start + digits.len();
        if digits.is_empty() {
            let width = xml[start..].chars().next().map_or(0, char::len_utf8);
            multibyte |= width > 1;
            cursor += width;
        }
    }
    (maximum, multibyte)
}

/// The numbers of every quoted `rId<number>` in `xml`, also of one that names no entry.
fn quoted_id_numbers(xml: &[u8]) -> impl Iterator<Item = u64> {
    xml.windows(4).enumerate().filter_map(|(start, bytes)| {
        if !matches!(bytes, [b'"' | b'\'', b'r', b'I', b'd']) {
            return None;
        }
        let digits = xml[start + 4..]
            .iter()
            .take_while(|byte| byte.is_ascii_digit())
            .count();
        std::str::from_utf8(&xml[start + 4..start + 4 + digits])
            .ok()?
            .parse()
            .ok()
    })
}

/// Attribute location: source XML span or staged `appended` element span.
#[derive(Clone, Copy, Debug)]
enum Attr {
    Span(usize, usize),
    Appended(usize, usize, usize),
}

#[derive(Clone, Copy, Debug)]
struct RelationshipEntry {
    id: Option<Attr>,
    relationship_type: Option<Attr>,
    target: Option<Attr>,
    target_mode: Option<Attr>,
}

impl RelationshipEntry {
    fn parse(xml: &str, tag: &str) -> Self {
        let attr = |name: &str| {
            xml_attribute(tag, name).map(|value| {
                let start = value.as_ptr() as usize - xml.as_ptr() as usize;
                Attr::Span(start, start + value.len())
            })
        };
        Self {
            id: attr("Id"),
            relationship_type: attr("Type"),
            target: attr("Target"),
            target_mode: attr("TargetMode"),
        }
    }

    fn staged(element_position: usize, element: &str) -> Self {
        let attr = |name: &str| {
            xml_attribute(element, name).map(|value| {
                let start = value.as_ptr() as usize - element.as_ptr() as usize;
                Attr::Appended(element_position, start, start + value.len())
            })
        };
        Self {
            id: attr("Id"),
            relationship_type: attr("Type"),
            target: attr("Target"),
            target_mode: attr("TargetMode"),
        }
    }
}

/// A `.rels` part's entries plus staged appends; lookup maps build lazily.
/// Staged entries stay invisible to `external_hyperlink_id`/`existing_position`.
#[derive(Debug, Default)]
struct RelationshipsIndex {
    xml: String,
    entries: Vec<RelationshipEntry>,
    existing_count: usize,
    next_number: u64,
    named: Option<HashSet<u64>>,
    appended: Vec<String>,
    by_id: Option<HashMap<String, usize>>,
    external_hyperlink_ids: Option<HashMap<String, String>>,
    normalized_target_ids: Option<HashMap<String, String>>,
}

impl RelationshipsIndex {
    fn parse<'a>(
        bytes: &[u8],
        normalize_root: bool,
        source: impl FnOnce() -> Option<&'a [u8]>,
    ) -> Result<Self, ParseError> {
        let xml = String::from_utf8_lossy(bytes);
        let xml = if normalize_root {
            normalize_relationships_root(
                &without_root_prefix(&xml).unwrap_or_else(|| xml.into_owned()),
            )
        } else {
            xml.into_owned()
        };
        let (maximum, multibyte) = find_max_relationship_id(&xml);
        if multibyte && source().is_some_and(|bytes| !utf8_relationships(bytes)) {
            return Err(save_error("non-ASCII relationship ID in non-UTF-8 part"));
        }
        let entries: Vec<RelationshipEntry> = relationship_tags(&xml)
            .map(|tag| RelationshipEntry::parse(&xml, tag))
            .collect();
        Ok(Self {
            next_number: maximum.wrapping_add(1),
            existing_count: entries.len(),
            entries,
            xml,
            ..Self::default()
        })
    }

    fn attr<'a>(&'a self, attr: &Option<Attr>) -> Option<&'a str> {
        match attr {
            Some(Attr::Span(start, end)) => self.xml.get(*start..*end),
            Some(Attr::Appended(entry, start, end)) => self.appended.get(*entry)?.get(*start..*end),
            None => None,
        }
    }

    fn id<'a>(&'a self, entry: &RelationshipEntry) -> Option<&'a str> {
        self.attr(&entry.id)
    }

    fn target<'a>(&'a self, entry: &RelationshipEntry) -> Option<&'a str> {
        self.attr(&entry.target)
    }

    fn target_matches(&self, entry: &RelationshipEntry, href: &str) -> bool {
        self.target(entry)
            .is_some_and(|target| decode_xml_entities(target) == href)
    }

    fn is_external_hyperlink(&self, entry: &RelationshipEntry) -> bool {
        self.attr(&entry.relationship_type) == Some(relationship_types::HYPERLINK)
            && self.attr(&entry.target_mode) == Some("External")
    }

    fn ids(&mut self) -> &HashMap<String, usize> {
        if self.by_id.is_none() {
            let mut map = HashMap::with_capacity(self.entries.len());
            for (position, entry) in self.entries.iter().enumerate() {
                if let Some(id) = self.id(entry) {
                    map.entry(id.to_owned()).or_insert(position);
                }
            }
            self.by_id = Some(map);
        }
        self.by_id.as_ref().unwrap()
    }

    fn position(&mut self, id: &str) -> Option<usize> {
        self.ids().get(id).copied()
    }

    fn contains_id(&mut self, id: &str) -> bool {
        self.ids().contains_key(id)
    }

    fn existing_position(&mut self, id: &str) -> Option<usize> {
        let position = self.position(id)?;
        (position < self.existing_count).then_some(position)
    }

    fn entry(&self, position: usize) -> &RelationshipEntry {
        &self.entries[position]
    }

    fn external_hyperlink_id(&mut self, href: &str) -> Option<String> {
        if self.external_hyperlink_ids.is_none() {
            let mut map = HashMap::new();
            for position in 0..self.existing_count {
                let entry = self.entries[position];
                if self.is_external_hyperlink(&entry)
                    && let (Some(target), Some(id)) = (self.target(&entry), self.id(&entry))
                {
                    map.entry(decode_xml_entities(target))
                        .or_insert_with(|| id.to_owned());
                }
            }
            self.external_hyperlink_ids = Some(map);
        }
        self.external_hyperlink_ids
            .as_ref()
            .unwrap()
            .get(href)
            .cloned()
    }

    fn id_for_target(&mut self, target: &str) -> Option<String> {
        if self.normalized_target_ids.is_none() {
            let mut map = HashMap::new();
            for position in 0..self.entries.len() {
                let entry = self.entries[position];
                if let (Some(candidate), Some(id)) = (self.target(&entry), self.id(&entry)) {
                    map.entry(normalize_media_target(candidate).to_owned())
                        .or_insert_with(|| id.to_owned());
                }
            }
            self.normalized_target_ids = Some(map);
        }
        self.normalized_target_ids
            .as_ref()
            .unwrap()
            .get(normalize_media_target(target))
            .cloned()
    }

    fn xml_contains(&self, needle: &str) -> bool {
        self.xml.contains(needle) || self.appended.iter().any(|entry| entry.contains(needle))
    }

    fn next_id(&self) -> String {
        format!("rId{}", self.next_number)
    }

    /// The next id that neither these relationships nor the part that owns them names, so that
    /// a link of the part that leads nowhere does not come to lead to what is new.
    fn free_id(&mut self, package: &Package, path: &str) -> String {
        let named = self.named.get_or_insert_with(|| {
            let (folder, name) = path.rsplit_once("_rels/").unwrap_or_default();
            let owner = package.bytes(&format!("{folder}{}", name.trim_end_matches(".rels")));
            let owner = owner.into_iter().flat_map(quoted_id_numbers);
            quoted_id_numbers(self.xml.as_bytes())
                .chain(owner)
                .collect()
        });
        while named.contains(&self.next_number) {
            self.next_number = self.next_number.wrapping_add(1);
        }
        self.next_id()
    }

    fn push_new(
        &mut self,
        id: String,
        relationship_type: &str,
        target: String,
        target_mode: Option<&str>,
    ) {
        let element = format!(
            "<Relationship Id=\"{id}\" Type=\"{relationship_type}\" Target=\"{target}\"{}/>",
            target_mode
                .map(|mode| format!(" TargetMode=\"{mode}\""))
                .unwrap_or_default()
        );
        if let Some(number) = id.strip_prefix("rId").and_then(|suffix| {
            suffix
                .chars()
                .take_while(char::is_ascii_digit)
                .collect::<String>()
                .parse::<u64>()
                .ok()
        }) {
            self.next_number = self.next_number.max(number.wrapping_add(1));
        }
        let position = self.entries.len();
        let entry = RelationshipEntry::staged(self.appended.len(), &element);
        self.entries.push(entry);
        self.appended.push(element);
        if self.by_id.is_none() && self.normalized_target_ids.is_none() {
            return;
        }
        let entry = &self.entries[position];
        let id = self.id(entry).map(str::to_owned);
        let target = self.target(entry).map(str::to_owned);
        if let Some(map) = self.by_id.as_mut()
            && let Some(id) = id.clone()
        {
            map.entry(id).or_insert(position);
        }
        if let Some(map) = self.normalized_target_ids.as_mut()
            && let (Some(target), Some(id)) = (target, id)
        {
            map.entry(normalize_media_target(&target).to_owned())
                .or_insert(id);
        }
    }

    fn try_append_new(
        &mut self,
        id: String,
        relationship_type: &str,
        target: String,
        target_mode: Option<&str>,
    ) -> Option<String> {
        if !self.xml.contains("</Relationships>") {
            return None;
        }
        self.push_new(id, relationship_type, target, target_mode);
        append_before(&self.xml, "</Relationships>", &self.appended.concat())
    }

    fn serialize(&self) -> Option<String> {
        if self.appended.is_empty() {
            return None;
        }
        append_before(&self.xml, "</Relationships>", &self.appended.concat())
    }
}

/// What a save did with the pictures that had no relationship.
#[derive(Default)]
struct NewPictures {
    last_number: u64,
    extensions: HashSet<String>,
    /// The parts that lost one whose address holds no bytes, as one on the web, or whose
    /// relationships take no entry.
    unread: BTreeSet<String>,
    /// For each part, as `collectParts` names it: the length of the address and the id of each,
    /// in their order.
    told: Vec<(String, Vec<(usize, Option<String>)>)>,
}

/// Writes the files of new pictures.
fn process_new_images(
    request: &mut S13SaveRequest,
    relationships: &IndexMap<String, Relationship>,
    package: &mut Package,
) -> Result<NewPictures, ParseError> {
    let mut pictures = NewPictures {
        last_number: find_max_image_number(package),
        ..NewPictures::default()
    };
    let document = "word/_rels/document.xml.rels";
    let blocks = std::iter::once(&mut request.document.content);
    process_image_part(package, document, document, blocks, &mut pictures)?;
    let notes = "word/_rels/footnotes.xml.rels";
    let blocks = request
        .footnote_separators
        .iter_mut()
        .chain(request.footnotes.iter_mut())
        .map(|note| &mut note.content);
    process_image_part(package, notes, notes, blocks, &mut pictures)?;
    let notes = "word/_rels/endnotes.xml.rels";
    let blocks = request
        .endnote_separators
        .iter_mut()
        .chain(request.endnotes.iter_mut())
        .map(|note| &mut note.content);
    process_image_part(package, notes, notes, blocks, &mut pictures)?;

    for (entries, relationship_type) in [
        (&mut request.header_entries, relationship_types::HEADER),
        (&mut request.footer_entries, relationship_types::FOOTER),
    ] {
        for (relationship_id, story) in entries {
            let Some(relationship) = relationships.get(relationship_id) else {
                continue;
            };
            if relationship.relationship_type != relationship_type
                || relationship.target_mode == Some(TargetMode::External)
            {
                continue;
            }
            let target = relationship.target.as_str();
            let name = target
                .strip_prefix('/')
                .map_or(target, |path| path.strip_prefix("word/").unwrap_or(path));
            process_image_part(
                package,
                &owner_relationships_path(package, target)?,
                &format!("word/_rels/{name}.rels"),
                std::iter::once(&mut story.content),
                &mut pictures,
            )?;
        }
    }

    register_image_extensions(package, &pictures.extensions);
    Ok(pictures)
}

fn process_image_part<'a>(
    package: &mut Package,
    relationships_path: &str,
    name: &str,
    stories: impl Iterator<Item = &'a mut Vec<BlockContent>>,
    pictures: &mut NewPictures,
) -> Result<(), ParseError> {
    let mut relationships = read_rels_or_stub(package, relationships_path)?;
    let owner = package.resolve_path(relationships_path).to_owned();
    let takes_entries = relationships.xml.contains("</Relationships>");
    let mut told = Vec::new();
    for blocks in stories {
        visit_new_images(blocks, &mut |image| {
            let Some(source) = image
                .src
                .as_deref()
                .filter(|source| !source.is_empty() && image.relationship_id.is_empty())
            else {
                return true;
            };
            let length = if source.is_ascii() {
                source.len()
            } else {
                source.encode_utf16().count()
            };
            let decoded = decode_image_data_url(source).filter(|_| takes_entries);
            let Some((bytes, extension)) = decoded else {
                pictures.unread.insert(part_of_relationships(&owner));
                told.push((length, None));
                return false;
            };
            pictures.last_number += 1;
            let filename = format!("image{}.{extension}", pictures.last_number);
            let new_relationship_id = relationships.free_id(package, relationships_path);
            package.set(format!("word/media/{filename}"), bytes);
            relationships.push_new(
                new_relationship_id.clone(),
                relationship_types::IMAGE,
                media_target(&owner, &filename),
                None,
            );
            pictures.extensions.insert(extension.to_owned());
            told.push((length, Some(new_relationship_id.clone())));
            image.relationship_id = new_relationship_id;
            true
        });
    }
    if !told.is_empty() {
        pictures.told.push((name.to_owned(), told));
    }
    if let Some(updated) = relationships.serialize() {
        package.set_text(relationships_path, updated);
    }
    Ok(())
}

/// The target of a file in `word/media`, as the part whose relationships are at `path` names it.
fn media_target(path: &str, filename: &str) -> String {
    let beside = path.starts_with("word/_rels/");
    format!("{}media/{filename}", if beside { "" } else { "/word/" })
}

fn run_has_drawing_image(run: &Run) -> bool {
    run.content
        .iter()
        .any(|content| matches!(content, RunContent::Drawing { .. }))
}

fn inline_has_drawing_image(node: &InlineNode, control: bool, revision: bool) -> bool {
    match node {
        InlineNode::Run(run) => run_has_drawing_image(run),
        InlineNode::Hyperlink(link) => written_link_children(link, Within::new(control, revision))
            .any(|child| inline_has_drawing_image(child, control, revision)),
        InlineNode::InlineSdt(sdt) => sdt
            .content
            .iter()
            .any(|child| inline_has_drawing_image(child, true, revision)),
        InlineNode::Tracked(change) => change
            .content
            .iter()
            .any(|child| inline_has_drawing_image(child, control, true)),
        InlineNode::SimpleField(field) => field.content.iter().any(run_has_drawing_image),
        InlineNode::ComplexField(field) => {
            field.field_code.iter().any(run_has_drawing_image)
                || field
                    .structured_result
                    .as_ref()
                    .filter(|result| !result.spans_paragraphs())
                    .and_then(|result| result.inline.as_ref())
                    .map_or_else(
                        || field.field_result.iter().any(run_has_drawing_image),
                        |nodes| {
                            nodes
                                .iter()
                                .any(|child| inline_has_drawing_image(child, control, revision))
                        },
                    )
        }
        _ => false,
    }
}

fn blocks_have_drawing_image(blocks: &[BlockContent]) -> bool {
    blocks.iter().any(|block| match block {
        BlockContent::Paragraph(paragraph) => {
            paragraph.content.iter().any(|content| match content {
                ParagraphContent::Inline(node) => inline_has_drawing_image(node, false, false),
                ParagraphContent::Tracked(tracked) => tracked
                    .content
                    .iter()
                    .any(|node| inline_has_drawing_image(node, false, true)),
                _ => false,
            })
        }
        BlockContent::Table(table) => table.rows.iter().any(|row| {
            row.cells
                .iter()
                .any(|cell| blocks_have_drawing_image(&cell.content))
        }),
        BlockContent::BlockSdt(control) => blocks_have_drawing_image(&control.content),
        BlockContent::RawXml(_) => false,
    })
}

/// Visits the pictures a save may add, and takes out those `keep` says no to.
fn visit_new_images(blocks: &mut [BlockContent], keep: &mut impl FnMut(&mut Image) -> bool) {
    for block in blocks {
        if !blocks_have_drawing_image(std::slice::from_ref(block)) {
            continue;
        }
        match block {
            BlockContent::Paragraph(paragraph) => {
                for content in &mut Arc::make_mut(paragraph).content {
                    match content {
                        ParagraphContent::Inline(node) => {
                            visit_inline_images(node, keep, false, false)
                        }
                        ParagraphContent::Tracked(tracked) => {
                            for inline in &mut tracked.content {
                                visit_inline_images(inline, keep, false, true);
                            }
                        }
                        _ => {}
                    }
                }
            }
            BlockContent::Table(table) => {
                for row in &mut Arc::make_mut(table).rows {
                    for cell in &mut row.cells {
                        visit_new_images(&mut cell.content, keep);
                    }
                }
            }
            BlockContent::BlockSdt(control) => {
                visit_new_images(&mut Arc::make_mut(control).content, keep);
            }
            BlockContent::RawXml(_) => {}
        }
    }
}

fn visit_inline_images(
    node: &mut InlineNode,
    keep: &mut impl FnMut(&mut Image) -> bool,
    mut control: bool,
    mut revision: bool,
) {
    let children = match node {
        InlineNode::Run(run) => return visit_run_images(run, keep),
        InlineNode::SimpleField(field) => {
            for run in &mut field.content {
                visit_run_images(run, keep);
            }
            return;
        }
        InlineNode::ComplexField(field) => {
            for run in &mut field.field_code {
                visit_run_images(run, keep);
            }
            if let Some(nodes) = field
                .structured_result
                .as_mut()
                .filter(|result| !result.spans_paragraphs())
                .and_then(|result| result.inline.as_mut())
            {
                for node in nodes {
                    visit_inline_images(node, keep, control, revision);
                }
            } else {
                for run in &mut field.field_result {
                    visit_run_images(run, keep);
                }
            }
            return;
        }
        InlineNode::Hyperlink(link) => {
            let within = Within::new(control, revision);
            for child in within.link_children_mut(link) {
                if link_writes(child, within) {
                    visit_inline_images(child, keep, control, revision);
                }
            }
            return;
        }
        InlineNode::InlineSdt(sdt) => {
            control = true;
            &mut sdt.content
        }
        InlineNode::Tracked(change) => {
            revision = true;
            &mut change.content
        }
        _ => return,
    };
    for child in children {
        visit_inline_images(child, keep, control, revision);
    }
}

fn visit_run_images(run: &mut Run, keep: &mut impl FnMut(&mut Image) -> bool) {
    run.content.retain_mut(|content| match content {
        RunContent::Drawing { image, .. } => keep(image),
        _ => true,
    });
}

/// `word/document.xml` for `word/_rels/document.xml.rels`.
fn part_of_relationships(path: &str) -> String {
    path.replacen("_rels/", "", 1)
        .trim_end_matches(".rels")
        .to_owned()
}

fn decode_image_data_url(source: &str) -> Option<(Vec<u8>, &'static str)> {
    let plain = source
        .strip_prefix("data:")
        .and_then(|source| source.split_once(";base64,"))
        .filter(|(kind, encoded)| !kind.is_empty() && !encoded.is_empty())
        .and_then(|(kind, encoded)| {
            let bytes = base64::engine::general_purpose::STANDARD.decode(encoded);
            Some((kind.to_owned(), bytes.ok()?))
        });
    let (kind, bytes) = plain.or_else(|| crate::data_url::read(source))?;
    let extension = match kind.split(';').next().unwrap_or_default() {
        "image/png" => "png",
        "image/jpeg" => "jpeg",
        "image/gif" => "gif",
        "image/bmp" => "bmp",
        "image/tiff" => "tiff",
        "image/webp" => "webp",
        "image/svg+xml" => "svg",
        _ => "png",
    };
    Some((bytes, extension))
}

fn find_max_image_number(package: &Package) -> u64 {
    package
        .paths()
        .filter_map(|path| {
            let suffix = path.strip_prefix("word/media/image")?;
            let digits: String = suffix.chars().take_while(char::is_ascii_digit).collect();
            (!digits.is_empty() && suffix[digits.len()..].starts_with('.'))
                .then(|| digits.parse::<u64>().ok())
                .flatten()
        })
        .max()
        .unwrap_or(0)
}

fn register_image_extensions(package: &mut Package, extensions: &HashSet<String>) {
    if extensions.is_empty() {
        return;
    }
    let Some(mut content_types) = package.text("[Content_Types].xml") else {
        return;
    };
    let mut changed = false;
    // Preserve package discovery order for newly appended image parts.
    let mut ordered = Vec::new();
    for path in package.paths() {
        let Some(extension) = path
            .strip_prefix("word/media/")
            .and_then(|name| name.rsplit_once('.').map(|(_, extension)| extension))
        else {
            continue;
        };
        if extensions.contains(extension) && !ordered.iter().any(|seen| seen == extension) {
            ordered.push(extension.to_owned());
        }
    }
    for extension in ordered {
        let content_type = image_content_type(&extension);
        if let Some(updated) = part_links::with_extension(&content_types, &extension, content_type)
        {
            content_types = updated;
            changed = true;
        }
    }
    if changed {
        package.set_text("[Content_Types].xml", content_types);
    }
}

fn image_content_type(extension: &str) -> &'static str {
    match extension {
        "png" => "image/png",
        "jpg" | "jpeg" => "image/jpeg",
        "gif" => "image/gif",
        "bmp" => "image/bmp",
        "tif" | "tiff" => "image/tiff",
        "svg" => "image/svg+xml",
        "webp" => "image/webp",
        "wmf" => "image/x-wmf",
        "emf" => "image/x-emf",
        _ => "application/octet-stream",
    }
}

fn owner_relationships_path(package: &Package, target: &str) -> Result<String, ParseError> {
    let path = resolve_relative_path(&package.document_path, target)?;
    Ok(relationship_part_path(&path))
}

/// The same for the pictures behind the text of a header.
fn process_new_watermark_images(
    request: &mut S13SaveRequest,
    relationships: &IndexMap<String, Relationship>,
    package: &mut Package,
) -> Result<BTreeSet<String>, ParseError> {
    let mut image_number = find_max_image_number(package);
    let mut extensions = HashSet::new();
    let mut unread = BTreeSet::new();
    let mut written_media = HashMap::<String, String>::new();
    let mut rels_parts: IndexMap<String, RelationshipsIndex> = IndexMap::new();

    for (relationship_id, story) in &mut request.header_entries {
        let Some(Watermark::Picture {
            relationship_id: watermark_relationship_id,
            media_path,
            data_url,
            ..
        }) = story.watermark.as_mut()
        else {
            continue;
        };
        let Some(relationship) = relationships.get(relationship_id) else {
            continue;
        };
        if relationship.target_mode == Some(TargetMode::External) {
            continue;
        }
        let story_path = resolve_relative_path(&package.document_path, &relationship.target)?;
        let relationships_path = relationship_part_path(&story_path);
        let rels = match rels_parts.entry(relationships_path.clone()) {
            Entry::Occupied(entry) => entry.into_mut(),
            Entry::Vacant(entry) => entry.insert(read_rels_or_stub(package, &relationships_path)?),
        };

        if watermark_relationship_id
            .as_ref()
            .is_some_and(|id| rels.contains_id(id))
        {
            continue;
        }

        let filename = if let Some(path) = media_path.as_deref() {
            path.rsplit('/')
                .next()
                .filter(|name| !name.is_empty())
                .map(str::to_owned)
        } else if let Some(source) = data_url.as_deref().filter(|source| is_data_url(source)) {
            if let Some(filename) = written_media.get(source) {
                Some(filename.clone())
            } else if let Some((bytes, extension)) = decode_image_data_url(source) {
                image_number += 1;
                let filename = format!("image{image_number}.{extension}");
                package.set(format!("word/media/{filename}"), bytes);
                extensions.insert(extension.to_owned());
                written_media.insert(source.to_owned(), filename.clone());
                Some(filename)
            } else {
                unread.insert(story_path);
                None
            }
        } else {
            None
        };
        let Some(filename) = filename else { continue };
        let target = media_target(&relationships_path, &filename);

        if let Some(existing) = rels.id_for_target(&target) {
            *watermark_relationship_id = Some(existing);
            continue;
        }

        let new_relationship_id = rels.free_id(package, &relationships_path);
        if let Some(updated) = rels.try_append_new(
            new_relationship_id.clone(),
            relationship_types::IMAGE,
            target,
            None,
        ) {
            package.set_text(&relationships_path, updated);
            *watermark_relationship_id = Some(new_relationship_id);
        }
    }

    register_image_extensions(package, &extensions);
    Ok(unread)
}

fn normalize_media_target(target: &str) -> &str {
    target
        .strip_prefix("./")
        .or_else(|| target.strip_prefix('/'))
        .unwrap_or(target)
        .strip_prefix("word/")
        .unwrap_or_else(|| {
            target
                .strip_prefix("./")
                .or_else(|| target.strip_prefix('/'))
                .unwrap_or(target)
        })
}

fn relationship_tags(xml: &str) -> impl Iterator<Item = &str> {
    XmlTagIter::new(xml, "Relationship")
}

struct XmlTagIter<'a> {
    xml: &'a str,
    name: &'static str,
    cursor: usize,
}

impl<'a> XmlTagIter<'a> {
    fn new(xml: &'a str, name: &'static str) -> Self {
        Self {
            xml,
            name,
            cursor: 0,
        }
    }
}

impl<'a> Iterator for XmlTagIter<'a> {
    type Item = &'a str;

    fn next(&mut self) -> Option<Self::Item> {
        let opening = format!("<{}", self.name);
        while let Some(relative) = self.xml[self.cursor..].find(&opening) {
            let start = self.cursor + relative;
            let boundary = self.xml.as_bytes().get(start + opening.len()).copied();
            if !matches!(boundary, Some(b' ' | b'\t' | b'\r' | b'\n' | b'/' | b'>')) {
                self.cursor = start + opening.len();
                continue;
            }
            let end = find_tag_end(self.xml.as_bytes(), start)?;
            self.cursor = end + 1;
            return Some(&self.xml[start..=end]);
        }
        None
    }
}

fn xml_attribute<'a>(tag: &'a str, name: &str) -> Option<&'a str> {
    let needle = format!("{name}=\"");
    let start = tag.find(&needle)? + needle.len();
    let end = tag[start..].find('"')? + start;
    Some(&tag[start..end])
}

fn process_new_hyperlinks(
    request: &mut S13SaveRequest,
    relationships: &IndexMap<String, Relationship>,
    package: &mut Package,
) -> Result<(), ParseError> {
    process_hyperlink_part(
        package,
        "word/_rels/document.xml.rels",
        std::iter::once(&mut request.document.content),
    )?;
    process_hyperlink_part(
        package,
        "word/_rels/footnotes.xml.rels",
        request
            .footnote_separators
            .iter_mut()
            .chain(request.footnotes.iter_mut())
            .map(|note| &mut note.content),
    )?;
    process_hyperlink_part(
        package,
        "word/_rels/endnotes.xml.rels",
        request
            .endnote_separators
            .iter_mut()
            .chain(request.endnotes.iter_mut())
            .map(|note| &mut note.content),
    )?;
    for (entries, relationship_type) in [
        (&mut request.header_entries, relationship_types::HEADER),
        (&mut request.footer_entries, relationship_types::FOOTER),
    ] {
        for (relationship_id, story) in entries {
            let Some(relationship) = relationships.get(relationship_id) else {
                continue;
            };
            if relationship.relationship_type != relationship_type
                || relationship.target_mode == Some(TargetMode::External)
            {
                continue;
            }
            process_hyperlink_part(
                package,
                &owner_relationships_path(package, &relationship.target)?,
                std::iter::once(&mut story.content),
            )?;
        }
    }
    Ok(())
}

fn process_hyperlink_part<'a>(
    package: &mut Package,
    relationships_path: &str,
    stories: impl Iterator<Item = &'a mut Vec<BlockContent>>,
) -> Result<(), ParseError> {
    let mut relationships = read_rels_or_stub(package, relationships_path)?;
    for blocks in stories {
        visit_hyperlinks(blocks, &mut |hyperlink| {
            // Bookmark anchors resolve inside the owning story and never need
            // an OPC relationship, even though the parser also exposes their
            // convenient `#anchor` form through `href`.
            if hyperlink
                .anchor
                .as_deref()
                .is_some_and(|value| !value.is_empty())
            {
                return;
            }
            let current = hyperlink
                .relationship_id
                .as_deref()
                .and_then(|id| relationships.existing_position(id))
                .map(|position| *relationships.entry(position));
            let Some(href) = hyperlink.href.as_deref().filter(|href| !href.is_empty()) else {
                if current.is_none() {
                    hyperlink.relationship_id = None;
                }
                return;
            };

            if current
                .as_ref()
                .is_some_and(|entry| relationships.target_matches(entry, href))
            {
                return;
            }
            if let Some(existing) = relationships.external_hyperlink_id(href) {
                hyperlink.relationship_id = Some(existing);
                return;
            }

            let new_relationship_id = relationships.free_id(package, relationships_path);
            relationships.push_new(
                new_relationship_id.clone(),
                relationship_types::HYPERLINK,
                escape_xml(href),
                Some("External"),
            );
            hyperlink.relationship_id = Some(new_relationship_id);
        });
    }
    if let Some(updated) = relationships.serialize() {
        package.set_text(relationships_path, updated);
    }
    Ok(())
}

fn block_has_hyperlink(block: &BlockContent) -> bool {
    match block {
        BlockContent::Paragraph(paragraph) => {
            paragraph.content.iter().any(|content| match content {
                ParagraphContent::Inline(InlineNode::Hyperlink(_)) => true,
                ParagraphContent::Inline(node) => inline_has_hyperlink(node, false, false),
                ParagraphContent::Tracked(change) => change
                    .content
                    .iter()
                    .any(|node| inline_has_hyperlink(node, false, true)),
                _ => false,
            })
        }
        BlockContent::Table(table) => table.rows.iter().any(|row| {
            row.cells
                .iter()
                .any(|cell| cell.content.iter().any(block_has_hyperlink))
        }),
        BlockContent::BlockSdt(sdt) => sdt.content.iter().any(block_has_hyperlink),
        BlockContent::RawXml(_) => false,
    }
}

/// Whether a link in a field, a control or a tracked change may need a new relationship: one
/// without a relationship id, and every one in both a control and a tracked change.
fn needs_relationship(link: &Hyperlink, control: bool, revision: bool) -> bool {
    control && revision || link.relationship_id.as_deref().is_none_or(str::is_empty)
}

fn inline_has_hyperlink(node: &InlineNode, control: bool, revision: bool) -> bool {
    match node {
        InlineNode::Hyperlink(link) => {
            needs_relationship(link, control, revision)
                || link
                    .structured_children
                    .as_ref()
                    .unwrap_or(&link.children)
                    .iter()
                    .any(|child| inline_has_hyperlink(child, control, revision))
        }
        InlineNode::InlineSdt(sdt) => sdt
            .content
            .iter()
            .any(|child| inline_has_hyperlink(child, true, revision)),
        InlineNode::Tracked(change) => change
            .content
            .iter()
            .any(|child| inline_has_hyperlink(child, control, true)),
        InlineNode::ComplexField(field) => field
            .structured_result
            .as_ref()
            .filter(|result| !result.spans_paragraphs())
            .and_then(|result| result.inline.as_ref())
            .is_some_and(|nodes| {
                nodes
                    .iter()
                    .any(|child| inline_has_hyperlink(child, control, revision))
            }),
        _ => false,
    }
}

fn visit_inline_hyperlinks(
    node: &mut InlineNode,
    visit: &mut impl FnMut(&mut Hyperlink),
    mut control: bool,
    mut revision: bool,
) {
    let children = match node {
        InlineNode::Hyperlink(link) => {
            if needs_relationship(link, control, revision) {
                visit(link);
            }
            link.structured_children
                .as_mut()
                .unwrap_or(&mut link.children)
        }
        InlineNode::InlineSdt(sdt) => {
            control = true;
            &mut sdt.content
        }
        InlineNode::Tracked(change) => {
            revision = true;
            &mut change.content
        }
        InlineNode::ComplexField(field) => {
            let Some(nodes) = field
                .structured_result
                .as_mut()
                .filter(|result| !result.spans_paragraphs())
                .and_then(|result| result.inline.as_mut())
            else {
                return;
            };
            nodes
        }
        _ => return,
    };
    for child in children {
        visit_inline_hyperlinks(child, visit, control, revision);
    }
}

fn visit_hyperlinks(blocks: &mut [BlockContent], visit: &mut impl FnMut(&mut Hyperlink)) {
    for block in blocks {
        if !block_has_hyperlink(block) {
            continue;
        }
        match block {
            BlockContent::Paragraph(paragraph) => {
                for content in &mut Arc::make_mut(paragraph).content {
                    match content {
                        ParagraphContent::Inline(node) => {
                            if let InlineNode::Hyperlink(link) = node {
                                visit(link);
                            }
                            visit_inline_hyperlinks(node, visit, false, false);
                        }
                        ParagraphContent::Tracked(change) => {
                            for node in &mut change.content {
                                visit_inline_hyperlinks(node, visit, false, true);
                            }
                        }
                        _ => {}
                    }
                }
            }
            BlockContent::Table(table) => {
                for row in &mut Arc::make_mut(table).rows {
                    for cell in &mut row.cells {
                        visit_hyperlinks(&mut cell.content, visit);
                    }
                }
            }
            BlockContent::BlockSdt(sdt) => visit_hyperlinks(&mut Arc::make_mut(sdt).content, visit),
            BlockContent::RawXml(_) => {}
        }
    }
}

fn decode_xml_entities(value: &str) -> String {
    let mut decoded = String::with_capacity(value.len());
    let mut cursor = 0usize;
    while let Some(relative) = value[cursor..].find('&') {
        let start = cursor + relative;
        decoded.push_str(&value[cursor..start]);
        let Some(relative_end) = value[start..].find(';') else {
            decoded.push_str(&value[start..]);
            return decoded;
        };
        let end = start + relative_end;
        let entity = &value[start + 1..end];
        let replacement = match entity {
            "lt" => Some('<'),
            "gt" => Some('>'),
            "quot" => Some('"'),
            "apos" => Some('\''),
            "amp" => Some('&'),
            value if value.starts_with("#x") => u32::from_str_radix(&value[2..], 16)
                .ok()
                .and_then(char::from_u32),
            value if value.starts_with('#') => value[1..].parse().ok().and_then(char::from_u32),
            _ => None,
        };
        if let Some(replacement) = replacement {
            decoded.push(replacement);
        } else {
            decoded.push_str(&value[start..=end]);
        }
        cursor = end + 1;
    }
    decoded.push_str(&value[cursor..]);
    decoded
}

#[derive(Clone, Copy, Debug, PartialEq, Eq)]
struct Span {
    start: usize,
    end: usize,
}

#[derive(Clone, Debug, Default)]
struct ParagraphIndex {
    count: usize,
    by_id: HashMap<String, Vec<Span>>,
}

/// Patch only the requested `w14:paraId` paragraphs from a complete serialized
/// document part. Returns `None` whenever the two documents cannot be proven
/// structurally compatible with a selective save.
pub fn build_patched_document_xml(
    original_xml: &str,
    serialized_xml: &str,
    changed_ids: &[String],
) -> Option<String> {
    if changed_ids.is_empty() {
        return Some(original_xml.to_owned());
    }

    let original = index_paragraphs(original_xml)?;
    let serialized = index_paragraphs(serialized_xml)?;
    if original.count != serialized.count {
        return None;
    }

    let mut replacements = Vec::with_capacity(changed_ids.len());
    for id in changed_ids {
        let [original_span] = original.by_id.get(id)?.as_slice() else {
            return None;
        };
        let [serialized_span] = serialized.by_id.get(id)?.as_slice() else {
            return None;
        };
        replacements.push((
            *original_span,
            &serialized_xml[serialized_span.start..serialized_span.end],
        ));
    }
    crate::sort::sort_by(&mut replacements, &|(left, _), (right, _)| {
        right.start.cmp(&left.start)
    });

    let mut patched = original_xml.to_owned();
    for (span, replacement) in &replacements {
        patched.replace_range(span.start..span.end, replacement);
    }
    let written = replacements.iter().map(|(_, xml)| *xml);
    declares_prefixes(original_xml, serialized_xml, &patched, written)?.then_some(patched)
}

const UNDECLARED_PREFIX: &str = "a changed paragraph needs a prefix the source does not declare";

/// Whether `patched`, the `source` with the `written` paragraphs, declares every prefix these
/// use, and the source's root none of them for another namespace than the root of `serialized`.
/// The Strict namespace of a prefix is not another one.
fn declares_prefixes<'a>(
    source: &str,
    serialized: &str,
    patched: &str,
    written: impl IntoIterator<Item = &'a str>,
) -> Option<bool> {
    let bound = root_bindings(source)?;
    let expected = root_bindings(serialized)?;
    let mut below_root = false;
    for xml in written {
        for prefix in required_prefixes(xml)? {
            match (bound.get(prefix), expected.get(prefix)) {
                (None, _) => below_root = true,
                (Some(uri), Some(expected))
                    if uri != expected && strict_namespace(expected) != Some(*uri) =>
                {
                    return Some(false);
                }
                _ => {}
            }
        }
    }
    Some(!below_root || required_prefixes(patched)?.is_empty())
}

/// Census of every `w:p` a full serialize would emit for this model. The walk
/// mirrors the serializer's emission rules (table-cell fallbacks included) so
/// a count mismatch proves the model no longer lines up with the source part;
/// `allocates_ids` flags generated `wp:docPr/@id` draws that would move the
/// seeded id allocator relative to a whole-document serialize.
#[derive(Default)]
struct SelectiveParagraphIndex<'a> {
    count: usize,
    in_control: bool,
    in_revision: bool,
    by_id: HashMap<String, Vec<Arc<Paragraph>>>,
    changed: HashSet<&'a str>,
    allocates_ids: bool,
}

impl<'a> SelectiveParagraphIndex<'a> {
    fn new(changed_ids: &'a [String]) -> Self {
        Self {
            changed: changed_ids.iter().map(String::as_str).collect(),
            ..Self::default()
        }
    }

    fn story(&mut self, blocks: &[BlockContent]) -> Option<()> {
        for block in blocks {
            match block {
                BlockContent::Paragraph(paragraph) => self.paragraph(paragraph)?,
                BlockContent::Table(table) => self.table(table)?,
                BlockContent::BlockSdt(sdt) => {
                    self.raw_subtree(sdt.properties.raw_properties_xml.as_deref(), "sdtPr")?;
                    self.raw_subtree(sdt.properties.raw_end_properties_xml.as_deref(), "sdtEndPr")?;
                    self.story(&sdt.content)?;
                }
                BlockContent::RawXml(raw) => self.fragment(&raw.xml)?,
            }
        }
        Some(())
    }

    fn table(&mut self, table: &Table) -> Option<()> {
        for row in &table.rows {
            for cell in &row.cells {
                self.cell(cell)?;
            }
        }
        Some(())
    }

    fn cell(&mut self, cell: &TableCell) -> Option<()> {
        // Mirrors `serialize_table_cell`: an empty cell emits a `<w:p/>` fallback.
        self.story(&cell.content)?;
        if cell.content.is_empty() {
            self.count += 1;
        }
        Some(())
    }

    fn paragraph(&mut self, paragraph: &Arc<Paragraph>) -> Option<()> {
        self.count += 1;
        if let Some(id) = emitted_paragraph_id(paragraph)
            && self.changed.contains(id)
        {
            self.by_id
                .entry(id.to_owned())
                .or_default()
                .push(Arc::clone(paragraph));
        }
        for content in &paragraph.content {
            match content {
                ParagraphContent::Inline(node) => self.inline(node)?,
                ParagraphContent::Tracked(change) => {
                    if matches!(
                        change.node_type.as_str(),
                        "insertion" | "deletion" | "moveFrom" | "moveTo"
                    ) {
                        let previous = std::mem::replace(&mut self.in_revision, true);
                        self.tracked(&change.content)?;
                        self.in_revision = previous;
                    }
                }
                _ => {}
            }
        }
        Some(())
    }

    fn tracked(&mut self, content: &[InlineNode]) -> Option<()> {
        content.iter().try_for_each(|item| self.inline(item))
    }

    fn inline(&mut self, node: &InlineNode) -> Option<()> {
        match node {
            InlineNode::Run(run) => self.run(run),
            InlineNode::Hyperlink(hyperlink) => self.hyperlink(hyperlink),
            InlineNode::BookmarkStart(_) | InlineNode::BookmarkEnd(_) => Some(()),
            InlineNode::SimpleField(field) => {
                for run in &field.content {
                    self.run(run)?;
                }
                Some(())
            }
            InlineNode::ComplexField(field) => {
                for run in &field.field_code {
                    self.run(run)?;
                }
                match field
                    .structured_result
                    .as_ref()
                    .filter(|result| !result.spans_paragraphs())
                    .and_then(|result| result.inline.as_ref())
                {
                    Some(nodes) => {
                        for node in nodes {
                            self.inline(node)?;
                        }
                    }
                    None => {
                        for run in &field.field_result {
                            self.run(run)?;
                        }
                    }
                }
                Some(())
            }
            InlineNode::InlineSdt(sdt) => {
                self.raw_subtree(sdt.properties.raw_properties_xml.as_deref(), "sdtPr")?;
                self.raw_subtree(sdt.properties.raw_end_properties_xml.as_deref(), "sdtEndPr")?;
                let previous = std::mem::replace(&mut self.in_control, true);
                for item in &sdt.content {
                    self.inline(item)?;
                }
                self.in_control = previous;
                Some(())
            }
            InlineNode::Tracked(change) => {
                let previous = std::mem::replace(&mut self.in_revision, true);
                self.tracked(&change.content)?;
                self.in_revision = previous;
                Some(())
            }
            InlineNode::Math(math) => {
                if !math.omml_xml.is_empty() {
                    self.count += count_paragraph_elements(&math_subtree(&math.omml_xml).ok()?)?;
                }
                Some(())
            }
            InlineNode::RawXml(raw) => self.fragment(&raw.xml),
        }
    }

    fn hyperlink(&mut self, hyperlink: &Hyperlink) -> Option<()> {
        let within = Within::new(self.in_control, self.in_revision);
        for child in written_link_children(hyperlink, within) {
            self.inline(child)?;
        }
        Some(())
    }

    fn run(&mut self, run: &Run) -> Option<()> {
        for content in &run.content {
            match content {
                RunContent::Drawing { image, .. } => {
                    if image.id.as_deref().is_none_or(str::is_empty) {
                        self.allocates_ids = true;
                    }
                }
                RunContent::Shape { shape, .. } => {
                    if shape.id.as_deref().is_none_or(str::is_empty) {
                        self.allocates_ids = true;
                    }
                    if let Some(text_body) = shape.text_body.as_ref() {
                        for value in &text_body.content {
                            let block: BlockContent = crate::json::read_model_tree(value).ok()?;
                            self.story(std::slice::from_ref(&block))?;
                        }
                    }
                }
                RunContent::HorizontalRule { rule } => self.fragment(&rule.xml)?,
                RunContent::Chart { chart, .. } => {
                    self.raw_subtree_required(chart.drawing_xml.as_deref(), "drawing")?;
                }
                RunContent::OpaqueDrawing { xml, .. } => self.fragment(xml)?,
                _ => {}
            }
        }
        Some(())
    }

    fn fragment(&mut self, xml: &str) -> Option<()> {
        validate_replayed_fragment(xml).ok()?;
        self.count += count_paragraph_elements(xml)?;
        Some(())
    }

    fn raw_subtree(&mut self, xml: Option<&str>, local_name: &'static str) -> Option<()> {
        let Some(xml) = xml else { return Some(()) };
        validate_raw_subtree(xml, "w", local_name).ok()?;
        self.count += count_paragraph_elements(xml)?;
        Some(())
    }

    fn raw_subtree_required(&mut self, xml: Option<&str>, local_name: &'static str) -> Option<()> {
        validate_raw_subtree(xml?, "w", local_name).ok()?;
        self.count += count_paragraph_elements(xml?)?;
        Some(())
    }
}

/// `w14:paraId` exactly as the paragraph serializer would emit it: the typed
/// id first, then the first replayed attribute of that name.
fn emitted_paragraph_id(paragraph: &Paragraph) -> Option<&str> {
    if let Some(id) = paragraph.para_id.as_deref().filter(|id| !id.is_empty()) {
        return Some(id);
    }
    paragraph
        .extra_attributes
        .iter()
        .find(|attribute| attribute.name == "w14:paraId")
        .map(|attribute| attribute.value.as_str())
}

/// Count `<w:p>` element starts in an already-validated fragment, skipping
/// comments and CDATA like `index_paragraphs` does.
fn count_paragraph_elements(xml: &str) -> Option<usize> {
    let bytes = xml.as_bytes();
    let mut count = 0usize;
    let mut cursor = 0usize;
    while cursor < bytes.len() {
        let Some(relative) = bytes[cursor..].iter().position(|byte| *byte == b'<') else {
            break;
        };
        let start = cursor + relative;
        if bytes[start..].starts_with(b"<!--") {
            cursor = find_bytes(bytes, start + 4, b"-->")? + 3;
            continue;
        }
        if bytes[start..].starts_with(b"<![CDATA[") {
            cursor = find_bytes(bytes, start + 9, b"]]>")? + 3;
            continue;
        }
        let end = find_tag_end(bytes, start)?;
        if is_open_paragraph_tag(&bytes[start..=end]) {
            count += 1;
        }
        cursor = end + 1;
    }
    Some(count)
}

/// Splice only the changed `w14:paraId` paragraphs into the untouched source
/// part. `None` whenever the result cannot be proven identical to the
/// serialize-then-patch path (whose behavior and errors the fallback preserves).
fn build_selective_document_xml(
    document: &DocumentBody,
    original_xml: &str,
    changed_ids: &[String],
    context: &mut SerializerContext,
) -> Result<Option<String>, ParseError> {
    let mut index = SelectiveParagraphIndex::new(changed_ids);
    if index.story(&document.content).is_none() || index.allocates_ids {
        return Ok(None);
    }
    if changed_ids.is_empty() {
        return Ok(Some(original_xml.to_owned()));
    }
    let Some(original) = index_paragraphs(original_xml) else {
        return Ok(None);
    };
    if index.count != original.count {
        return Ok(None);
    }

    let mut targets = Vec::with_capacity(changed_ids.len());
    for id in changed_ids {
        let Some(&span) = original
            .by_id
            .get(id)
            .filter(|spans| spans.len() == 1)
            .and_then(|spans| spans.first())
        else {
            return Ok(None);
        };
        let Some([paragraph]) = index.by_id.get(id).map(Vec::as_slice) else {
            return Ok(None);
        };
        targets.push((span, paragraph.as_ref()));
    }
    if targets
        .iter()
        .any(|(span, _)| original_xml[span.start..span.end].contains("fldChar"))
    {
        context.field_spans =
            FieldSpans::from_document(original_xml, &document.content, None, |_, paragraph| {
                emitted_paragraph_id(paragraph).is_some_and(|id| index.changed.contains(id))
            });
    }
    let mut replacements = targets
        .into_iter()
        .map(|(span, paragraph)| Ok((span, serialize_paragraph(paragraph, context)?)))
        .collect::<Result<Vec<_>, ParseError>>()?;
    crate::sort::sort_by(&mut replacements, &|(left, _), (right, _)| {
        right.start.cmp(&left.start)
    });

    let mut patched = original_xml.to_owned();
    for (span, replacement) in &replacements {
        patched.replace_range(span.start..span.end, replacement);
    }
    let written = replacements.iter().map(|(_, xml)| xml.as_str());
    if declares_prefixes(original_xml, &document_root(document), &patched, written) != Some(true) {
        return Err(save_error(UNDECLARED_PREFIX));
    }
    Ok(Some(patched))
}

/// The range boundaries inside the element at `path`, counted by name and the value of `w:id`.
fn ranges<'a>(root: &'a XmlElement, path: &[u32]) -> BTreeMap<(&'a str, Option<String>), usize> {
    const STRICT: &str = "http://purl.oclc.org/ooxml/wordprocessingml/main";
    let mut counts = BTreeMap::new();
    let mut scope = Vec::new();
    let mut pending = vec![(root, 0)];
    while let Some((element, depth)) = pending.pop() {
        scope.truncate(depth);
        scope.push(element);
        let mut children = element.child_elements().map(|child| (child, depth + 1));
        if let Some(&index) = path.get(depth) {
            pending.extend(children.nth(index as usize));
            continue;
        }
        pending.extend(children);
        let name = element.local_name();
        let range = |kind: &str| {
            matches!(kind, "comment" | "moveFrom" | "moveTo") || kind.starts_with("customXml")
        };
        let boundary = matches!(name, "permStart" | "permEnd")
            || matches!(name, "bookmarkStart" | "bookmarkEnd")
            || name.strip_suffix("RangeStart").is_some_and(range)
            || name.strip_suffix("RangeEnd").is_some_and(range);
        let word = |prefix: Option<&str>| {
            let key = prefix.map_or_else(|| "xmlns".to_owned(), |p| format!("xmlns:{p}"));
            let bound = scope.iter().rev().find_map(|e| e.attribute(None, &key));
            bound.is_some_and(|uri| [namespaces::W, namespaces::W14, STRICT].contains(&uri))
        };
        if boundary && word(element.namespace_prefix()) {
            let id = element.attributes.iter().find_map(|(key, value)| {
                word(Some(key.strip_suffix(":id")?)).then(|| {
                    let number = value.trim().parse::<i64>();
                    number.map_or_else(|_| value.clone(), |id| id.to_string())
                })
            });
            *counts.entry((name, id)).or_default() += 1;
        }
    }
    counts
}

/// Replaces the content of the `w:p` elements `sources` address in the original main document
/// part with that of their serialized model paragraphs; every other byte of the part, the
/// paragraphs' start tags and properties included, is kept.
fn build_source_patched_document_xml(
    document: &DocumentBody,
    original: &[u8],
    sources: &S13SourceParagraphs,
    context: &mut SerializerContext,
) -> Result<String, ParseError> {
    if format!("{:x}", crate::sha256::digest(original)) != sources.part_sha256.to_ascii_lowercase()
    {
        return Err(save_error(
            "the main document part is not the one the source paragraphs address",
        ));
    }
    let original_xml = std::str::from_utf8(original)
        .map_err(|_| save_error("the main document part is not UTF-8"))?;
    let limits = crate::xml::ParseLimits::default();
    let parse = |xml| parse_xml(xml, "word/document.xml", &mut ParseBudget::new(&limits));
    let parsed = parse(original)?;
    let root = parsed
        .root()
        .ok_or_else(|| save_error("the main document part has no root element"))?;
    if root.attribute(None, "xmlns:w")
        != Some("http://schemas.openxmlformats.org/wordprocessingml/2006/main")
    {
        return Err(save_error(
            "the main document part does not bind the w prefix to WordprocessingML",
        ));
    }
    let (body_index, body) = root
        .child_elements()
        .enumerate()
        .find(|(_, element)| element.matches_name("w", "body"))
        .ok_or_else(|| save_error("the main document part has no body"))?;
    let blocks = crate::block::story_block_elements(body);
    if original_xml.contains("fldChar") {
        let selected: HashSet<_> = sources
            .paragraphs
            .iter()
            .filter_map(|target| blocks.get(target.block)?.1.paragraph_ordinal)
            .collect();
        context.field_spans = FieldSpans::from_blocks(&blocks, &document.content, |element, _| {
            element
                .paragraph_ordinal
                .is_some_and(|ordinal| selected.contains(&ordinal))
        });
    }
    let mut required = Vec::new();
    let mut replacements = Vec::with_capacity(sources.paragraphs.len());
    for target in &sources.paragraphs {
        let Some((relative, element)) = blocks.get(target.block) else {
            return Err(save_error(format!(
                "body block {} does not exist",
                target.block
            )));
        };
        let expected: Vec<u32> = std::iter::once(body_index as u32)
            .chain(relative.iter().copied())
            .collect();
        if expected != target.path || !element.matches_name("w", "p") {
            return Err(save_error(format!(
                "body block {} is not the paragraph at the addressed path",
                target.block
            )));
        }
        let Some(BlockContent::Paragraph(paragraph)) = document.content.get(target.block) else {
            return Err(save_error(format!(
                "model block {} is not a paragraph",
                target.block
            )));
        };
        let span = element_span(original_xml, &target.path)
            .ok_or_else(|| save_error("an addressed paragraph has no lexical span"))?;
        let serialized = serialize_paragraph(paragraph, context)?;
        let replacement =
            replace_paragraph_content(&original_xml[span.clone()], &serialized, element)
                .ok_or_else(|| save_error("an addressed paragraph cannot be patched"))?;
        let counts = ranges(root, &target.path);
        if !counts.is_empty() {
            required.push((&target.path, counts));
        }
        replacements.push((span, replacement));
    }
    crate::sort::sort_by(&mut replacements, &|(left, _), (right, _)| {
        right.start.cmp(&left.start)
    });
    if replacements
        .windows(2)
        .any(|pair| pair[1].0.end > pair[0].0.start)
    {
        return Err(save_error("source paragraphs overlap"));
    }
    let mut patched = original_xml.to_owned();
    for (span, replacement) in &replacements {
        patched.replace_range(span.clone(), replacement);
    }
    let written = replacements.iter().map(|(_, xml)| xml.as_str());
    if declares_prefixes(original_xml, &document_root(document), &patched, written) != Some(true) {
        return Err(save_error(UNDECLARED_PREFIX));
    }
    if !required.is_empty() {
        let saved = parse(patched.as_bytes())?;
        let root = saved
            .root()
            .ok_or_else(|| save_error("missing w:document"))?;
        for (path, before) in required {
            let after = ranges(root, path);
            if let Some((key, _)) = before.into_iter().find(|(k, n)| after.get(k) < Some(n)) {
                return Err(save_error(format!(
                    "a selected paragraph would lose w:{}",
                    key.0
                )));
            }
        }
    }
    Ok(patched)
}

/// Where a `w:p` element's content starts, after its start tag and any leading `w:pPr`, and
/// where it ends; `None` unless `xml` is exactly one `w:p` element.
pub(super) fn paragraph_content(xml: &str) -> Option<(usize, usize, bool)> {
    let bytes = xml.as_bytes();
    let start = next_markup(bytes, 0)?;
    let open = &bytes[start.start..start.end];
    if start.start != 0 || !is_open_paragraph_tag(open) {
        return None;
    }
    if start.kind == (MarkupKind::Open { self_closing: true }) {
        return (start.end == xml.len()).then_some((start.end, start.end, true));
    }
    let close = xml.len().checked_sub("</w:p>".len())?;
    if !xml.ends_with("</w:p>") {
        return None;
    }
    let mut cursor = start.end;
    let first = loop {
        let markup = next_markup(bytes, cursor)?;
        match markup.kind {
            MarkupKind::Other => cursor = markup.end,
            _ => break markup,
        }
    };
    let properties = first.kind != MarkupKind::Close
        && std::str::from_utf8(&bytes[first.start..first.end])
            .ok()
            .is_some_and(|tag| {
                tag.starts_with("<w:pPr")
                    && matches!(
                        tag.as_bytes().get(6),
                        Some(b'>' | b'/' | b' ' | b'\t' | b'\r' | b'\n')
                    )
            });
    let content = if properties {
        element_span(xml, &[0])
            .filter(|span| span.start == first.start)?
            .end
    } else {
        start.end
    };
    Some((content, close, false))
}

fn permission_marker(name: &str) -> bool {
    matches!(crate::xml::local_name(name), "permStart" | "permEnd")
}

/// First and last content elements enclosed by leading permission starts or trailing ends.
fn permission_content_span(paragraph: &XmlElement) -> Option<(u32, u32)> {
    let mut first = None;
    let mut last = 0;
    let mut marked = false;
    let mut trailing = false;
    let mut pending: Vec<&XmlElement> = Vec::new();
    for (index, child) in paragraph.child_elements().enumerate() {
        pending.extend(child.child_elements());
        while let Some(node) = pending.pop() {
            if permission_marker(&node.name) {
                return None;
            }
            pending.extend(node.child_elements());
        }
        if permission_marker(&child.name) {
            trailing = first.is_some();
            let expected = if trailing { "w:permEnd" } else { "w:permStart" };
            if child.name != expected
                || child.attributes.get("w:id")?.trim().is_empty()
                || !child.children.is_empty()
            {
                return None;
            }
            marked = true;
        } else if child.name == "w:pPr" {
            if index != 0 {
                return None;
            }
        } else {
            if trailing {
                return None;
            }
            last = index as u32;
            first.get_or_insert(last);
        }
    }
    marked.then_some((first?, last))
}

/// Replaces paragraph content while retaining source properties and enclosing permissions.
fn replace_paragraph_content(
    original: &str,
    serialized: &str,
    paragraph: &XmlElement,
) -> Option<String> {
    let (kept, _, self_closing) = paragraph_content(original)?;
    let (content, end, _) = paragraph_content(serialized)?;
    let written = &serialized[content..end];
    if super::permissions::has_markers(original)
        && let Some((first, last)) = permission_content_span(paragraph)
        && (!written.contains("perm")
            || crate::paragraph_identity::tags(written)
                .is_some_and(|tags| tags.iter().all(|tag| !permission_marker(tag.name))))
    {
        let from = element_span(original, &[first])?.start;
        let to = element_span(original, &[last])?.end;
        let mut xml = original.to_owned();
        xml.replace_range(from..to, written);
        return Some(xml);
    }
    let mut patched = String::with_capacity(original.len() + serialized.len());
    if self_closing {
        let tag = original
            .trim_end_matches('>')
            .trim_end_matches('/')
            .trim_end();
        patched.push_str(tag);
        patched.push('>');
    } else {
        patched.push_str(&original[..kept]);
    }
    patched.push_str(written);
    patched.push_str("</w:p>");
    Some(patched)
}

/// One tag, comment, CDATA section, processing instruction or declaration.
struct Markup {
    start: usize,
    end: usize,
    kind: MarkupKind,
}

#[derive(Clone, Copy, Eq, PartialEq)]
enum MarkupKind {
    Open { self_closing: bool },
    Close,
    Other,
}

fn next_markup(bytes: &[u8], from: usize) -> Option<Markup> {
    let start = from + bytes.get(from..)?.iter().position(|byte| *byte == b'<')?;
    let rest = &bytes[start..];
    let (end, kind) = if rest.starts_with(b"<!--") {
        (find_bytes(bytes, start + 4, b"-->")? + 3, MarkupKind::Other)
    } else if rest.starts_with(b"<![CDATA[") {
        (find_bytes(bytes, start + 9, b"]]>")? + 3, MarkupKind::Other)
    } else if rest.starts_with(b"<?") {
        (find_bytes(bytes, start + 2, b"?>")? + 2, MarkupKind::Other)
    } else if rest.starts_with(b"<!") {
        (find_tag_end(bytes, start)? + 1, MarkupKind::Other)
    } else if rest.starts_with(b"</") {
        (find_tag_end(bytes, start)? + 1, MarkupKind::Close)
    } else {
        let end = find_tag_end(bytes, start)?;
        (
            end + 1,
            MarkupKind::Open {
                self_closing: is_self_closing(&bytes[start..=end]),
            },
        )
    };
    Some(Markup { start, end, kind })
}

/// The byte span of the element `path` reaches by element-child ordinals from the root element
/// of `xml`, found lexically so the bytes around it can be kept exactly.
pub fn element_span(xml: &str, path: &[u32]) -> Option<std::ops::Range<usize>> {
    let bytes = xml.as_bytes();
    let mut cursor = 0;
    let mut current = loop {
        let markup = next_markup(bytes, cursor)?;
        match markup.kind {
            MarkupKind::Open { .. } => break markup,
            MarkupKind::Other => cursor = markup.end,
            MarkupKind::Close => return None,
        }
    };
    for &ordinal in path {
        if current.kind
            != (MarkupKind::Open {
                self_closing: false,
            })
        {
            return None;
        }
        let (mut cursor, mut depth, mut index) = (current.end, 0usize, 0u32);
        current = loop {
            let markup = next_markup(bytes, cursor)?;
            cursor = markup.end;
            match markup.kind {
                MarkupKind::Open { self_closing } => {
                    if depth == 0 {
                        if index == ordinal {
                            break markup;
                        }
                        index += 1;
                    }
                    if !self_closing {
                        depth += 1;
                    }
                }
                MarkupKind::Close if depth == 0 => return None,
                MarkupKind::Close => depth -= 1,
                MarkupKind::Other => {}
            }
        };
    }
    if current.kind == (MarkupKind::Open { self_closing: true }) {
        return Some(current.start..current.end);
    }
    let (mut cursor, mut depth) = (current.end, 0usize);
    loop {
        let markup = next_markup(bytes, cursor)?;
        cursor = markup.end;
        match markup.kind {
            MarkupKind::Open {
                self_closing: false,
            } => depth += 1,
            MarkupKind::Close if depth == 0 => return Some(current.start..markup.end),
            MarkupKind::Close => depth -= 1,
            _ => {}
        }
    }
}

/// Updates direct-child core-property text using a fixed clock.
pub fn update_core_properties(
    core_xml: &str,
    update_modified_date: bool,
    modified_by: Option<&str>,
    now: &str,
) -> String {
    let mut updated = core_xml.to_owned();
    if update_modified_date {
        let value = format!(
            "<dcterms:modified xsi:type=\"dcterms:W3CDTF\">{}</dcterms:modified>",
            escape_xml(now)
        );
        updated = replace_text_element(&updated, "dcterms:modified", &value).unwrap_or_else(|| {
            insert_before_closing(&updated, "cp:coreProperties", &value)
                .unwrap_or_else(|| updated.clone())
        });
    }
    if let Some(modified_by) = modified_by.filter(|value| !value.is_empty()) {
        let mut modifier = escape_xml(modified_by);
        modifier.retain(crate::xml::is_legal_xml_character);
        let value = format!("<cp:lastModifiedBy>{modifier}</cp:lastModifiedBy>");
        updated =
            replace_text_element(&updated, "cp:lastModifiedBy", &value).unwrap_or_else(|| {
                insert_before_closing(&updated, "cp:coreProperties", &value)
                    .unwrap_or_else(|| updated.clone())
            });
    }
    updated
}

fn replace_text_element(xml: &str, name: &str, replacement: &str) -> Option<String> {
    let opening = format!("<{name}");
    let closing = format!("</{name}>");
    let start = xml.find(&opening)?;
    let opening_end = find_tag_end(xml.as_bytes(), start)?;
    let content = &xml[opening_end + 1..];
    let next_tag = content.find('<')?;
    if !content[next_tag..].starts_with(&closing) {
        return None;
    }
    let end = opening_end + 1 + next_tag + closing.len();
    let mut result = String::with_capacity(xml.len() - (end - start) + replacement.len());
    result.push_str(&xml[..start]);
    result.push_str(replacement);
    result.push_str(&xml[end..]);
    Some(result)
}

fn insert_before_closing(xml: &str, name: &str, value: &str) -> Option<String> {
    let closing = format!("</{name}>");
    let offset = xml.find(&closing)?;
    let mut result = String::with_capacity(xml.len() + value.len());
    result.push_str(&xml[..offset]);
    result.push_str(value);
    result.push_str(&xml[offset..]);
    Some(result)
}

fn index_paragraphs(xml: &str) -> Option<ParagraphIndex> {
    let bytes = xml.as_bytes();
    let mut index = ParagraphIndex::default();
    let mut open: Vec<(usize, Option<String>)> = Vec::new();
    let mut cursor = 0usize;

    while cursor < bytes.len() {
        let relative = bytes[cursor..].iter().position(|byte| *byte == b'<')?;
        let start = cursor + relative;
        if bytes[start..].starts_with(b"<!--") {
            cursor = find_bytes(bytes, start + 4, b"-->")? + 3;
            continue;
        }
        if bytes[start..].starts_with(b"<![CDATA[") {
            cursor = find_bytes(bytes, start + 9, b"]]>")? + 3;
            continue;
        }
        let end = find_tag_end(bytes, start)?;
        let tag = &bytes[start..=end];

        if is_open_paragraph_tag(tag) {
            index.count += 1;
            let id = paragraph_id(tag);
            if is_self_closing(tag) {
                if let Some(id) = id {
                    index.by_id.entry(id).or_default().push(Span {
                        start,
                        end: end + 1,
                    });
                }
            } else {
                open.push((start, id));
            }
        } else if is_close_paragraph_tag(tag) {
            let (paragraph_start, id) = open.pop()?;
            if let Some(id) = id {
                index.by_id.entry(id).or_default().push(Span {
                    start: paragraph_start,
                    end: end + 1,
                });
            }
        }
        cursor = end + 1;
    }

    open.is_empty().then_some(index)
}

fn is_open_paragraph_tag(tag: &[u8]) -> bool {
    tag.starts_with(b"<w:p")
        && matches!(
            tag.get(4),
            Some(b'>') | Some(b'/') | Some(b' ' | b'\t' | b'\r' | b'\n')
        )
}

fn is_close_paragraph_tag(tag: &[u8]) -> bool {
    tag == b"</w:p>"
}

fn is_self_closing(tag: &[u8]) -> bool {
    tag[..tag.len().saturating_sub(1)]
        .iter()
        .rev()
        .find(|byte| !byte.is_ascii_whitespace())
        == Some(&b'/')
}

fn paragraph_id(tag: &[u8]) -> Option<String> {
    let mut cursor = 4usize;
    while cursor < tag.len() {
        while tag.get(cursor).is_some_and(u8::is_ascii_whitespace) {
            cursor += 1;
        }
        if matches!(tag.get(cursor), None | Some(b'>' | b'/')) {
            break;
        }
        let name_start = cursor;
        while tag
            .get(cursor)
            .is_some_and(|byte| !byte.is_ascii_whitespace() && !matches!(byte, b'=' | b'>' | b'/'))
        {
            cursor += 1;
        }
        let name = &tag[name_start..cursor];
        while tag.get(cursor).is_some_and(u8::is_ascii_whitespace) {
            cursor += 1;
        }
        if tag.get(cursor) != Some(&b'=') {
            continue;
        }
        cursor += 1;
        while tag.get(cursor).is_some_and(u8::is_ascii_whitespace) {
            cursor += 1;
        }
        let quote = *tag.get(cursor)?;
        if !matches!(quote, b'\'' | b'"') {
            return None;
        }
        cursor += 1;
        let value_start = cursor;
        while tag.get(cursor) != Some(&quote) {
            cursor += 1;
            if cursor >= tag.len() {
                return None;
            }
        }
        if name == b"w14:paraId" {
            return std::str::from_utf8(&tag[value_start..cursor])
                .ok()
                .map(str::to_owned);
        }
        cursor += 1;
    }
    None
}

fn find_tag_end(bytes: &[u8], start: usize) -> Option<usize> {
    let mut quote = None;
    for (offset, byte) in bytes.get(start + 1..)?.iter().copied().enumerate() {
        match (quote, byte) {
            (None, b'\'' | b'"') => quote = Some(byte),
            (Some(current), byte) if current == byte => quote = None,
            (None, b'>') => return Some(start + 1 + offset),
            _ => {}
        }
    }
    None
}

fn find_bytes(haystack: &[u8], start: usize, needle: &[u8]) -> Option<usize> {
    haystack
        .get(start..)?
        .windows(needle.len())
        .position(|window| window == needle)
        .map(|offset| start + offset)
}

#[cfg(test)]
mod tests {
    use super::*;
    use serde_json::json;
    use sha2::{Digest, Sha256};

    mod paragraph_patch_tests {
        include!("paragraph_patch/s13_tests.rs");
    }

    #[test]
    fn relationship_ids_are_read_in_either_quotes_and_under_any_prefix() {
        let xml = "<p:Relationships xmlns:p='u'><!-- <Relationship Id='gone'/> --><p:Relationship Id='a'/><Relationship Id=\"b\"/><Relationship  Id = 'c&amp;d'></Relationship></p:Relationships>";
        let mut ids: Vec<_> = listed_relationship_ids(xml).into_iter().collect();
        ids.sort();
        assert_eq!(ids, ["a", "b", "c&d"]);
    }

    fn determinism() -> serde_json::Value {
        json!({
            "seed": "0123456789abcdef0123456789abcdef0123456789abcdef0123456789abcdef",
            "now": "2030-01-02T03:04:05.006Z"
        })
    }

    fn text_paragraph(text: &str, para_id: Option<&str>) -> serde_json::Value {
        let mut paragraph = json!({
            "type": "paragraph",
            "content": [{
                "type": "run",
                "content": [{ "type": "text", "text": text }]
            }]
        });
        if let Some(para_id) = para_id {
            paragraph["paraId"] = json!(para_id);
        }
        paragraph
    }

    fn image_paragraph(data_url: &str) -> serde_json::Value {
        json!({
            "type": "paragraph",
            "content": [{
                "type": "run",
                "content": [{
                    "type": "drawing",
                    "image": {
                        "type": "image",
                        "rId": "",
                        "src": data_url,
                        "size": { "width": 9525, "height": 9525 },
                        "wrap": { "type": "inline" }
                    }
                }]
            }]
        })
    }

    fn base_package(document_xml: &str) -> Vec<u8> {
        ooxml_opc::rezip_parts(&[
            (
                "[Content_Types].xml".to_owned(),
                br#"<Types><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/><Override PartName="/word/document.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"/></Types>"#.to_vec(),
            ),
            (
                "_rels/.rels".to_owned(),
                br#"<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="word/document.xml"/></Relationships>"#.to_vec(),
            ),
            ("word/document.xml".to_owned(), document_xml.as_bytes().to_vec()),
            (
                "word/_rels/document.xml.rels".to_owned(),
                br#"<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"></Relationships>"#.to_vec(),
            ),
            (
                "docProps/core.xml".to_owned(),
                br#"<cp:coreProperties><dcterms:modified>past</dcterms:modified></cp:coreProperties>"#.to_vec(),
            ),
            ("word/media/keep.bin".to_owned(), vec![0, 1, 2, 255]),
            ("custom/opaque.dat".to_owned(), b"opaque\0bytes".to_vec()),
        ])
        .expect("base package")
    }

    fn part_map(bytes: &[u8]) -> IndexMap<String, Vec<u8>> {
        ooxml_opc::unzip_parts(bytes)
            .expect("unzip")
            .into_iter()
            .collect()
    }

    fn picture_blip(png: &str, svg: &str) -> String {
        format!(
            r#"<a:blip r:embed="{png}"><a:alphaModFix amt="50000"/><a:extLst><a:ext uri="{SVG_BLIP_EXTENSION_URI}"><asvg:svgBlip xmlns:asvg="http://schemas.microsoft.com/office/drawing/2016/SVG/main" r:embed="{svg}"/></a:ext></a:extLst></a:blip>"#
        )
    }

    fn picture_package(container: &str, body: &[&str]) -> Vec<u8> {
        let bindings = format!(
            r#"xmlns:w="{}" xmlns:wp="{}" xmlns:a="{}" xmlns:pic="{}" xmlns:r="{}""#,
            namespaces::W,
            namespaces::WP,
            namespaces::A,
            namespaces::PIC,
            namespaces::R
        );
        let picture = |blip: &str| {
            format!(
                r#"<w:p><w:r><w:drawing><wp:{container}><wp:extent cx="1000000" cy="500000"/><a:graphic><a:graphicData uri="{}"><pic:pic><pic:blipFill>{blip}</pic:blipFill><pic:spPr/></pic:pic></a:graphicData></a:graphic></wp:{container}></w:drawing></w:r></w:p>"#,
                namespaces::PIC
            )
        };
        let body: String = body.iter().map(|blip| picture(blip)).collect();
        let mut parts = part_map(&base_package(&format!(
            r#"<w:document {bindings}><w:body>{body}<w:sectPr><w:headerReference w:type="default" r:id="header"/></w:sectPr></w:body></w:document>"#
        )));
        let header = picture(&picture_blip("png", "headerSvg"));
        let note = picture(&picture_blip("png", "noteSvg"));
        parts.insert(
            "word/header1.xml".into(),
            format!("<w:hdr {bindings}>{header}</w:hdr>").into_bytes(),
        );
        parts.insert(
            "word/footnotes.xml".into(),
            format!(
                r#"<w:footnotes {bindings}><w:footnote w:id="1">{note}</w:footnote></w:footnotes>"#
            )
            .into_bytes(),
        );
        for (part, svg) in [
            ("document", "bodySvg"),
            ("header1", "headerSvg"),
            ("footnotes", "noteSvg"),
        ] {
            let image = relationship_types::IMAGE;
            let mut rels = format!(
                r#"<Relationships xmlns="{}"><Relationship Id="png" Type="{image}" Target="media/{part}.png"/><Relationship Id="{svg}" Type="{image}" Target="media/{part}.svg"/>"#,
                namespaces::PR
            );
            if part == "document" {
                rels.push_str(&format!(
                    r#"<Relationship Id="header" Type="{}" Target="header1.xml"/><Relationship Id="notes" Type="{}" Target="footnotes.xml"/><Relationship Id="other" Type="{image}" Target="media/other.svg"/>"#,
                    relationship_types::HEADER, relationship_types::FOOTNOTES
                ));
            }
            rels.push_str("</Relationships>");
            parts.insert(format!("word/_rels/{part}.xml.rels"), rels.into_bytes());
            parts.insert(format!("word/media/{part}.png"), part.as_bytes().to_vec());
            parts.insert(
                format!("word/media/{part}.svg"),
                format!(r#"<svg id="{svg}"/>"#).into_bytes(),
            );
        }
        parts.insert("word/media/other.svg".into(), b"<svg/>".to_vec());
        ooxml_opc::rezip_parts(&parts.into_iter().collect::<Vec<_>>()).unwrap()
    }

    fn picture_request(original: &[u8]) -> S13SaveRequest {
        let package = crate::parse_docx_s9_wire(original, Default::default())
            .unwrap()
            .document
            .package;
        serde_json::from_value(json!({
            "determinism": determinism(),
            "document": {
                "content": package.document.content,
                "finalSectionProperties": package.document.final_section_properties
            },
            "headerEntries": package.header_entries.unwrap_or_default(),
            "footnotes": package.footnotes.unwrap_or_default(),
            "relationshipEntries": package.relationship_entries,
            "options": { "updateModifiedDate": false }
        }))
        .unwrap()
    }

    #[test]
    fn two_saves_keep_the_svg_beside_a_png_in_the_body_header_and_footnotes() {
        for container in ["inline", "anchor"] {
            let original = picture_package(container, &[&picture_blip("png", "bodySvg")]);
            let source = part_map(&original);
            let mut current = original;
            for _ in 0..2 {
                current = write_docx_s13(picture_request(&current), &current).unwrap();
                let saved = part_map(&current);
                for (part, svg) in [
                    ("document", "bodySvg"),
                    ("header1", "headerSvg"),
                    ("footnotes", "noteSvg"),
                ] {
                    let xml = String::from_utf8_lossy(&saved[&format!("word/{part}.xml")]);
                    assert!(xml.contains(&format!("</wp:{container}>")), "{xml}");
                    let expected = picture_blip("png", svg);
                    assert!(xml.contains(&expected), "{xml}");
                    for path in [
                        format!("word/_rels/{part}.xml.rels"),
                        format!("word/media/{part}.png"),
                        format!("word/media/{part}.svg"),
                    ] {
                        assert_eq!(saved[&path], source[&path], "{path}");
                    }
                }
            }
        }
    }

    #[test]
    fn only_the_blips_own_svg_extension_counts() {
        let uri = SVG_BLIP_EXTENSION_URI.to_ascii_lowercase();
        let ext = format!(r#"<a:ext uri="{uri}"><asvg:svgBlip r:embed="s&#118;g"/></a:ext>"#);
        let xml = format!(
            r#"<root xmlns:a="{}" xmlns:r="{}" xmlns:v="urn:schemas-microsoft-com:vml" xmlns:asvg="http://schemas.microsoft.com/office/drawing/2016/SVG/main">
              <a:blip r:embed="p&amp;g"><a:extLst>{ext}</a:extLst></a:blip>
              <a:blip r:embed="noList">{ext}</a:blip>
              <a:blip r:embed="wrong"><a:extLst><a:ext uri="{uri}"/><a:ext uri="other"><asvg:svgBlip r:embed="bad"/></a:ext></a:extLst></a:blip>
              <a:blip r:embed="nested"><a:other><a:extLst>{ext}</a:extLst></a:other></a:blip>
              <a:blip r:link="linked"><a:extLst>{ext}</a:extLst></a:blip>
              <a:blip r:embed="" r:link="linked"><a:extLst>{ext}</a:extLst></a:blip>
              <a:blip><a:extLst>{ext}</a:extLst></a:blip>
              <a:blip r:embed=""><a:extLst>{ext}</a:extLst></a:blip>
              <a:blip r:embed="shared"><a:extLst>{ext}</a:extLst></a:blip>
              <v:imagedata r:id="shared"/>
            </root>"#,
            namespaces::A,
            namespaces::R
        );
        assert_eq!(
            svg_blips_in_part(&xml),
            HashMap::from([("p&g".to_owned(), "svg".to_owned())])
        );
    }

    #[test]
    fn pictures_sharing_a_png_need_the_same_svg() {
        let pair = picture_blip("png", "bodySvg");
        for second in [
            picture_blip("png", "other"),
            r#"<a:blip r:embed="png"/>"#.to_owned(),
        ] {
            let original = picture_package("inline", &[&pair, &second]);
            let saved = part_map(&write_docx_s13(picture_request(&original), &original).unwrap());
            let xml = String::from_utf8_lossy(&saved["word/document.xml"]);
            assert_eq!(xml.matches(r#"<a:blip r:embed="png""#).count(), 2);
            assert!(!xml.contains("svgBlip"), "{xml}");
        }
    }

    #[test]
    fn a_replacement_png_does_not_inherit_the_svg() {
        let pair = picture_blip("png", "bodySvg");
        let original = picture_package("inline", &[&pair]);
        let mut request = picture_request(&original);
        visit_new_images(&mut request.document.content, &mut |image| {
            image.relationship_id.clear();
            image.src = Some("data:image/png;base64,AQID".into());
            true
        });
        let saved = part_map(&write_docx_s13(request, &original).unwrap());
        let xml = String::from_utf8_lossy(&saved["word/document.xml"]);
        assert_eq!(saved["word/media/image1.png"], [1, 2, 3]);
        assert!(xml.contains(r#"<a:blip r:embed="rId1""#), "{xml}");
        assert!(!xml.contains("svgBlip"), "{xml}");
    }

    #[test]
    fn selective_save_preserves_vml_group_xml_and_all_picture_children() {
        let pict = r#"<w:pict><v:group coordorigin='100,200' coordsize='1200,600' style='width:300pt;height:90pt'><v:shape style='left:100;top:200;width:300;height:150'><v:imagedata r:id='rId1'/></v:shape>
  <v:shape style='left:500;top:250;width:360;height:200'><v:imagedata r:id='rId2'/></v:shape><v:rect style='left:900;top:400;width:240;height:300'/></v:group></w:pict>"#;
        for commented in [false, true] {
            let markers = if commented {
                r#"<w:commentRangeStart w:id="7"/><w:r><w:t>Tail</w:t></w:r><w:commentRangeEnd w:id="7"/><w:r><w:rPr><w:rStyle w:val="CommentReference"/></w:rPr><w:commentReference w:id="7"/></w:r>"#
            } else {
                ""
            };
            let xml = format!(
                r#"<w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main" xmlns:w14="http://schemas.microsoft.com/office/word/2010/wordml" xmlns:v="urn:schemas-microsoft-com:vml" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"><w:body><w:p w14:paraId="AAAAAAAA"><w:r><w:t>Lead</w:t>{pict}</w:r>{markers}</w:p><w:p w14:paraId="BBBBBBBB"><w:r><w:t>Original</w:t></w:r></w:p></w:body></w:document>"#
            );
            let mut original_parts = part_map(&base_package(&xml));
            if commented {
                original_parts.insert(
                    "word/comments.xml".to_owned(),
                    br#"<w:comments xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"><w:comment w:id="7" w:author="Author"><w:p><w:r><w:t>Comment</w:t></w:r></w:p></w:comment></w:comments>"#.to_vec(),
                );
                for (path, bytes) in &mut original_parts {
                    let addition = match path.as_str() {
                        "[Content_Types].xml" => Some((
                            "</Types>",
                            r#"<Override PartName="/word/comments.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.comments+xml"/></Types>"#,
                        )),
                        "word/_rels/document.xml.rels" => Some((
                            "</Relationships>",
                            r#"<Relationship Id="rIdComments" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/comments" Target="comments.xml"/></Relationships>"#,
                        )),
                        _ => None,
                    };
                    if let Some((closing, replacement)) = addition {
                        *bytes = String::from_utf8_lossy(bytes)
                            .replace(closing, replacement)
                            .into_bytes();
                    }
                }
            }
            let original =
                ooxml_opc::rezip_parts(&original_parts.into_iter().collect::<Vec<_>>()).unwrap();
            let body = crate::s8::parse_docx_s8_projection(&original).unwrap().body;
            let body = serde_json::to_value(body).unwrap();
            let previews = &body["content"][0]["content"][0]["content"][1]["previews"];
            assert_eq!(previews.as_array().unwrap().len(), 2);
            if commented {
                assert_eq!(body["content"][0]["content"][1]["offset"], json!(5.0));
                assert_eq!(body["content"][0]["content"][3]["offset"], json!(9.0));
            }
            for mode in ["selective", "spliced", "full"] {
                for changed in [None, Some(0), Some(1)] {
                    let mut edited = body.clone();
                    let mut changed_ids = Vec::new();
                    let mut changed_ordinals = Vec::new();
                    if let Some(index) = changed {
                        edited["content"][index]["content"][0]["content"][0]["text"] =
                            json!("Edit");
                        changed_ids.push(if index == 0 { "AAAAAAAA" } else { "BBBBBBBB" });
                        changed_ordinals.push(index);
                    }
                    let mut request = json!({
                        "determinism": determinism(),
                        "document": edited,
                        "options": {"updateModifiedDate": false}
                    });
                    if mode == "selective" {
                        request["selective"] = json!({"changedParaIds": changed_ids});
                    } else if mode == "spliced" {
                        request["document"]["content"][0]["sourceOrdinal"] = json!(0);
                        request["document"]["content"][1]["sourceOrdinal"] = json!(1);
                        request["paragraphIds"] = json!({"splicedParts": [{
                            "part": "word/document.xml",
                            "sha256": format!("{:x}", Sha256::digest(xml.as_bytes())),
                            "paragraphs": [0, 1],
                            "changed": changed_ordinals
                        }]});
                    }
                    let request: S13SaveRequest = serde_json::from_value(request).unwrap();
                    let saved = write_docx_s13(request, &original).unwrap();
                    let parts = part_map(&saved);
                    let document = String::from_utf8_lossy(&parts["word/document.xml"]);
                    assert!(
                        document.contains("<v:group coordorigin=")
                            && document.contains("coordsize="),
                        "{mode}, {changed:?}, {commented}"
                    );
                    assert_eq!(document.matches("<w:pict>").count(), 1);
                    assert_eq!(document.matches("<v:group ").count(), 1);
                    assert_eq!(document.matches("<v:imagedata ").count(), 2);
                    assert!(!document.contains("<w:drawing"));
                    if changed.is_some() {
                        assert!(document.contains(">Edit</w:t>"));
                    } else if mode != "full" {
                        assert_eq!(document, xml);
                    }
                    let reopened = crate::s8::parse_docx_s8_projection(&saved).unwrap().body;
                    let reopened = serde_json::to_value(reopened).unwrap();
                    assert_eq!(
                        reopened["content"][0]["content"],
                        edited["content"][0]["content"]
                    );
                }
            }
        }
    }

    #[test]
    fn selective_patch_preserves_every_untouched_byte() {
        let original = concat!(
            "<?xml version=\"1.0\"?><w:document xmlns:w=\"urn:w\" xmlns:w14=\"urn:w14\"><w:body>",
            "<w:p w14:paraId=\"AAAA\"><w:r><w:t> old A </w:t></w:r></w:p>",
            "<!-- authored spacing -->",
            "<w:p custom=\"x\" w14:paraId='BBBB'><w:r><w:t>old B</w:t></w:r></w:p>",
            "</w:body></w:document>"
        );
        let serialized = concat!(
            "<w:document xmlns:w=\"urn:w\" xmlns:w14=\"urn:w14\"><w:body>",
            "<w:p w14:paraId=\"AAAA\"><w:r><w:t>new A</w:t></w:r></w:p>",
            "<w:p w14:paraId='BBBB'><w:r><w:t>new B</w:t></w:r></w:p>",
            "</w:body></w:document>"
        );
        let patched = build_patched_document_xml(original, serialized, &["BBBB".to_owned()])
            .expect("safe patch");
        assert!(patched.contains("<w:t> old A </w:t>"));
        assert!(patched.contains("<!-- authored spacing -->"));
        assert!(patched.contains("<w:t>new B</w:t>"));
        let original_b = "<w:p custom=\"x\" w14:paraId='BBBB'><w:r><w:t>old B</w:t></w:r></w:p>";
        let serialized_b = "<w:p w14:paraId='BBBB'><w:r><w:t>new B</w:t></w:r></w:p>";
        assert_eq!(patched, original.replace(original_b, serialized_b));
    }

    #[test]
    fn selective_patch_rejects_duplicates_and_structural_changes() {
        let duplicate = "<w:p w14:paraId=\"A\"/><w:p w14:paraId=\"A\"/>";
        let single = "<w:p w14:paraId=\"A\"/>";
        assert!(build_patched_document_xml(duplicate, duplicate, &["A".to_owned()]).is_none());
        assert!(build_patched_document_xml(single, duplicate, &["A".to_owned()]).is_none());
    }

    #[test]
    fn selective_patch_needs_every_prefix_declared_for_its_namespace() {
        let part = |root: &str, body: &str, content: &str| {
            format!(
                r#"<w:document xmlns:w="urn:w" xmlns:w14="urn:w14"{root}><w:body{body}><w:p w14:paraId="A">{content}</w:p></w:body></w:document>"#
            )
        };
        let math = format!(r#" xmlns:m="{}""#, namespaces::M);
        let strict = r#" xmlns:m="http://purl.oclc.org/ooxml/officeDocument/math""#;
        let own = r#" xmlns:x="urn:x""#;
        for (root, body, content, kept) in [
            (math.as_str(), "", "<m:oMath/>", true),
            (strict, "", "<m:oMath/>", true),
            ("", math.as_str(), "<m:oMath/>", true),
            (own, "", "<x:a/>", true),
            ("", "", "<m:oMath/>", false),
            (r#" xmlns:m="urn:other""#, "", "<m:oMath/>", false),
        ] {
            let source = part(root, body, "old");
            let patched =
                build_patched_document_xml(&source, &part(&math, "", content), &["A".to_owned()]);
            assert_eq!(
                patched,
                kept.then(|| part(root, body, content)),
                "{root}{body}"
            );
        }
    }

    #[test]
    fn core_properties_use_fixed_clock_and_escape_modifier() {
        let xml = "<cp:coreProperties><dcterms:modified old=\"1\">past</dcterms:modified></cp:coreProperties>";
        let updated =
            update_core_properties(xml, true, Some("A & <B>\""), "2030-01-02T03:04:05.006Z");
        assert_eq!(
            updated,
            "<cp:coreProperties><dcterms:modified xsi:type=\"dcterms:W3CDTF\">2030-01-02T03:04:05.006Z</dcterms:modified><cp:lastModifiedBy>A &amp; &lt;B&gt;&quot;</cp:lastModifiedBy></cp:coreProperties>"
        );
    }

    #[test]
    fn malformed_core_text_does_not_scan_across_markup() {
        let xml =
            "<cp:coreProperties><dcterms:modified><bad/></dcterms:modified></cp:coreProperties>";
        let updated = update_core_properties(xml, true, None, "2030-01-02T03:04:05.006Z");
        assert!(updated.contains("<dcterms:modified><bad/></dcterms:modified>"));
        assert!(updated.contains("2030-01-02T03:04:05.006Z"));
    }

    #[test]
    fn package_save_reuses_container_and_preserves_unowned_parts() {
        let original = base_package(
            "<w:document xmlns:w=\"http://schemas.openxmlformats.org/wordprocessingml/2006/main\"><w:body><w:p><w:r><w:t>old</w:t></w:r></w:p></w:body></w:document>",
        );
        let request: S13SaveRequest = serde_json::from_value(json!({
            "determinism": determinism(),
            "document": { "content": [text_paragraph("new", None)] },
            "options": { "updateModifiedDate": true }
        }))
        .expect("request");
        let saved = write_docx_s13(request, &original).expect("save");
        let before = part_map(&original);
        let after = part_map(&saved);

        assert_eq!(
            before.keys().collect::<Vec<_>>(),
            after.keys().collect::<Vec<_>>()
        );
        assert_eq!(after["custom/opaque.dat"], before["custom/opaque.dat"]);
        assert_eq!(after["word/media/keep.bin"], before["word/media/keep.bin"]);
        assert!(String::from_utf8_lossy(&after["word/document.xml"]).contains("<w:t>new</w:t>"));
        assert!(
            String::from_utf8_lossy(&after["docProps/core.xml"])
                .contains("2030-01-02T03:04:05.006Z")
        );
    }

    #[test]
    fn selective_package_save_keeps_unchanged_document_spans_exact() {
        let original_document = concat!(
            "<w:document xmlns:w=\"http://schemas.openxmlformats.org/wordprocessingml/2006/main\" xmlns:w14=\"http://schemas.microsoft.com/office/word/2010/wordml\"><w:body>",
            "<w:p w14:paraId=\"AAAAAAAA\"><w:r><w:t xml:space=\"preserve\"> keep me </w:t></w:r></w:p>",
            "<!-- opaque authored gap -->",
            "<w:p w14:paraId=\"BBBBBBBB\"><w:r><w:t>old</w:t></w:r></w:p>",
            "</w:body></w:document>"
        );
        let original = base_package(original_document);
        let request: S13SaveRequest = serde_json::from_value(json!({
            "determinism": determinism(),
            "document": {
                "content": [
                    text_paragraph("model copy", Some("AAAAAAAA")),
                    text_paragraph("edited", Some("BBBBBBBB"))
                ]
            },
            "options": { "updateModifiedDate": false },
            "selective": { "changedParaIds": ["BBBBBBBB"] }
        }))
        .expect("request");
        let saved = write_docx_s13(request, &original).expect("selective save");
        let parts = part_map(&saved);
        let document = String::from_utf8(parts["word/document.xml"].clone()).unwrap();
        assert!(document.contains("<w:t xml:space=\"preserve\"> keep me </w:t>"));
        assert!(document.contains("<!-- opaque authored gap -->"));
        assert!(document.contains("<w:t>edited</w:t>"));
        assert!(!document.contains("model copy"));
        assert_eq!(parts["custom/opaque.dat"], b"opaque\0bytes");
    }

    fn save_spanning_code(
        body: &str,
        source_ordinals: bool,
        projected: bool,
        edit: impl FnOnce(&mut Vec<BlockContent>),
    ) -> Vec<Vec<String>> {
        let document = format!(
            r#"<w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"><w:body>{body}</w:body></w:document>"#,
        );
        let original = base_package(&document);
        let options = crate::S9ParseOptions {
            source_ordinals,
            ..Default::default()
        };
        let parsed = crate::parse_docx_s9_wire(&original, options).unwrap();
        let mut content = parsed.document.package.document.content;
        if projected {
            for block in &mut content {
                let BlockContent::Paragraph(paragraph) = block else {
                    panic!("expected a paragraph");
                };
                Arc::make_mut(paragraph).content.retain(|child| {
                    !matches!(child, ParagraphContent::Inline(InlineNode::Run(run))
                        if run.content.iter().all(|item| matches!(item, RunContent::InstrText { .. } | RunContent::FieldChar { .. })))
                });
            }
        }
        edit(&mut content);
        let request = serde_json::from_value(json!({
            "determinism": determinism(),
            "document": { "content": content },
            "paragraphIds": projected.then(|| json!({})),
            "options": { "updateModifiedDate": false }
        }))
        .unwrap();
        let parts = part_map(&write_docx_s13(request, &original).unwrap());
        let limits = crate::xml::ParseLimits::default();
        let xml = crate::xml::parse_xml(
            &parts["word/document.xml"],
            "word/document.xml",
            &mut crate::xml::ParseBudget::new(&limits),
        )
        .unwrap();
        xml.root()
            .unwrap()
            .child("w", "body")
            .unwrap()
            .children_named("w", "p")
            .map(|paragraph| {
                paragraph
                    .children_named("w", "r")
                    .flat_map(|run| run.child_elements())
                    .filter_map(|item| match item.local_name() {
                        "fldChar" => item.attribute(Some("w"), "fldCharType").map(str::to_owned),
                        "instrText" | "t" => Some(item.text_content()),
                        _ => None,
                    })
                    .collect()
            })
            .collect()
    }

    #[test]
    fn whole_save_keeps_previous_output_for_nested_and_chained_spanning_code() {
        let body = concat!(
            r#"<w:p><w:r><w:fldChar w:fldCharType="begin"/></w:r><w:r><w:instrText xml:space="preserve"> IF </w:instrText></w:r></w:p>"#,
            r#"<w:p><w:r><w:fldChar w:fldCharType="begin"/></w:r><w:r><w:instrText>PAGE</w:instrText></w:r><w:r><w:fldChar w:fldCharType="separate"/></w:r><w:r><w:t>1</w:t></w:r><w:r><w:fldChar w:fldCharType="end"/></w:r>"#,
            r#"<w:r><w:instrText xml:space="preserve"> = 1 "yes" "no" </w:instrText></w:r></w:p>"#,
            r#"<w:p><w:r><w:fldChar w:fldCharType="separate"/></w:r><w:r><w:t>yes</w:t></w:r><w:r><w:fldChar w:fldCharType="end"/></w:r><w:r><w:t xml:space="preserve"> and </w:t></w:r>"#,
            r#"<w:r><w:fldChar w:fldCharType="begin"/></w:r><w:r><w:instrText>IF 1 = 1 "again" "no"</w:instrText></w:r></w:p>"#,
            r#"<w:p><w:r><w:fldChar w:fldCharType="separate"/></w:r><w:r><w:t>again</w:t></w:r><w:r><w:fldChar w:fldCharType="end"/></w:r></w:p>"#,
            r#"<w:p><w:r><w:t>old</w:t></w:r></w:p>"#,
        );
        let saved = save_spanning_code(body, true, true, |content| {
            content[4] = serde_json::from_value(text_paragraph("edited", None)).unwrap();
        });
        assert_eq!(
            saved,
            [
                vec!["begin", " IF ", "separate", "end"],
                vec!["begin", "PAGE", "separate", "1", "end"],
                vec![
                    "yes",
                    " and ",
                    "begin",
                    "IF 1 = 1 \"again\" \"no\"",
                    "separate",
                    "end"
                ],
                vec!["again"],
                vec!["edited"],
            ]
        );
    }

    #[test]
    fn whole_save_balances_nested_spanning_code_ending_in_one_paragraph() {
        let body = concat!(
            r#"<w:p><w:r><w:fldChar w:fldCharType="begin"/></w:r><w:r><w:instrText>IF</w:instrText></w:r></w:p>"#,
            r#"<w:p><w:r><w:fldChar w:fldCharType="begin"/></w:r><w:r><w:instrText>QUOTE</w:instrText></w:r></w:p>"#,
            r#"<w:p><w:r><w:fldChar w:fldCharType="separate"/></w:r><w:r><w:t>inner</w:t></w:r><w:r><w:fldChar w:fldCharType="end"/></w:r>"#,
            r#"<w:r><w:fldChar w:fldCharType="separate"/></w:r><w:r><w:t>outer</w:t></w:r><w:r><w:fldChar w:fldCharType="end"/></w:r></w:p>"#,
        );
        assert_eq!(
            save_spanning_code(body, true, true, |_| {}),
            [
                vec!["begin", "IF", "separate", "end"],
                vec!["begin", "QUOTE", "separate", "end"],
                vec!["inner", "outer"],
            ]
        );
    }

    const SPANNING_CODE: &str = concat!(
        r#"<w:p><w:r><w:fldChar w:fldCharType="begin"/></w:r><w:r><w:instrText>IF</w:instrText></w:r></w:p>"#,
        r#"<w:p><w:r><w:instrText>continued code</w:instrText></w:r></w:p>"#,
        r#"<w:p><w:r><w:fldChar w:fldCharType="separate"/></w:r><w:r><w:t>yes</w:t></w:r><w:r><w:fldChar w:fldCharType="end"/></w:r></w:p>"#,
    );

    #[test]
    fn whole_save_replays_source_ordinals_only_with_equal_run_properties() {
        for projected in [false, true] {
            assert_eq!(
                save_spanning_code(SPANNING_CODE, true, projected, |_| {}),
                [
                    vec!["begin", "IF"],
                    vec!["continued code"],
                    vec!["separate", "yes", "end"],
                ]
            );
        }
        let saved = save_spanning_code(SPANNING_CODE, true, true, |content| {
            let BlockContent::Paragraph(paragraph) = &mut content[2] else {
                panic!("expected the result paragraph");
            };
            let [ParagraphContent::Inline(InlineNode::Run(run))] =
                Arc::make_mut(paragraph).content.as_mut_slice()
            else {
                panic!("expected the result run");
            };
            run.formatting.get_or_insert_with(Default::default).bold = Some(true);
        });
        assert_eq!(
            saved,
            [vec!["begin", "IF", "separate", "end"], vec![], vec!["yes"]]
        );
    }

    #[test]
    fn whole_save_replays_spanning_code_with_projected_empty_runs() {
        let body = concat!(
            r#"<w:p><w:r><w:fldChar w:fldCharType="begin"/></w:r><w:r><w:instrText>IF</w:instrText></w:r></w:p>"#,
            r#"<w:p><w:r><w:rPr><w:b/></w:rPr><w:instrText>continued code</w:instrText></w:r></w:p>"#,
            r#"<w:p><w:r><w:instrText>more code</w:instrText></w:r></w:p>"#,
            r#"<w:p><w:r><w:fldChar w:fldCharType="separate"/></w:r><w:r><w:t>yes</w:t></w:r><w:r><w:fldChar w:fldCharType="end"/></w:r></w:p>"#,
        );
        for result in ["yes", "edited"] {
            let saved = save_spanning_code(body, true, true, |content| {
                let BlockContent::Paragraph(paragraph) = &mut content[3] else {
                    panic!("expected the result paragraph");
                };
                let [ParagraphContent::Inline(InlineNode::Run(run))] =
                    Arc::make_mut(paragraph).content.as_mut_slice()
                else {
                    panic!("expected the result run");
                };
                let [RunContent::Text { text, .. }] = run.content.as_mut_slice() else {
                    panic!("expected the result text");
                };
                *text = result.into();
                let mut empty_bold = run.clone();
                empty_bold.content.clear();
                empty_bold
                    .formatting
                    .get_or_insert_with(Default::default)
                    .bold = Some(true);

                let BlockContent::Paragraph(paragraph) = &mut content[1] else {
                    panic!("expected the code paragraph");
                };
                Arc::make_mut(paragraph)
                    .content
                    .push(ParagraphContent::Inline(InlineNode::Run(empty_bold)));
            });
            if result == "yes" {
                assert_eq!(
                    saved,
                    [
                        vec!["begin", "IF"],
                        vec!["continued code"],
                        vec!["more code"],
                        vec!["separate", "yes", "end"],
                    ]
                );
            } else {
                assert_eq!(
                    saved,
                    [
                        vec!["begin", "IF", "separate", "end"],
                        vec![],
                        vec![],
                        vec!["edited"],
                    ]
                );
            }
        }
    }

    #[test]
    fn whole_save_does_not_replay_deleted_code_by_position_without_ids() {
        let replace_deleted = |content: &mut Vec<BlockContent>| {
            content.remove(1);
            content.insert(
                1,
                serde_json::from_value(json!({"type": "paragraph", "content": []})).unwrap(),
            );
        };
        assert_eq!(
            save_spanning_code(SPANNING_CODE, false, false, replace_deleted),
            [
                vec!["begin", "IF", "separate", "end"],
                vec![],
                vec!["separate", "yes"],
            ]
        );
        assert_eq!(
            save_spanning_code(SPANNING_CODE, false, true, replace_deleted),
            [vec!["begin", "IF", "separate", "end"], vec![], vec!["yes"],]
        );
    }

    #[test]
    fn a_hyperlink_whose_target_the_model_hides_keeps_its_relationship() {
        let rels = r#"<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rIdFile" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/hyperlink" Target="file:///C:/shared/report.docx" TargetMode="External"/></Relationships>"#;
        let mut parts = ooxml_opc::unzip_parts(&base_package(
            "<w:document xmlns:w=\"http://schemas.openxmlformats.org/wordprocessingml/2006/main\" xmlns:r=\"http://schemas.openxmlformats.org/officeDocument/2006/relationships\"><w:body><w:p><w:hyperlink r:id=\"rIdFile\"><w:r><w:t>report</w:t></w:r></w:hyperlink></w:p></w:body></w:document>",
        ))
        .expect("unzip");
        for (name, bytes) in &mut parts {
            if name == "word/_rels/document.xml.rels" {
                *bytes = rels.as_bytes().to_vec();
            }
        }
        let original = ooxml_opc::rezip_parts(&parts).expect("package");
        let request: S13SaveRequest = serde_json::from_value(json!({
            "determinism": determinism(),
            "document": { "content": [{
                "type": "paragraph",
                "content": [{
                    "type": "hyperlink",
                    "href": "",
                    "rId": "rIdFile",
                    "children": [{ "type": "run", "content": [{ "type": "text", "text": "report" }] }]
                }]
            }] },
            "options": { "updateModifiedDate": false }
        }))
        .expect("request");
        let saved = part_map(&write_docx_s13(request, &original).expect("save"));
        assert_eq!(saved["word/_rels/document.xml.rels"], rels.as_bytes());
        let document = String::from_utf8(saved["word/document.xml"].clone()).unwrap();
        assert!(
            document.contains("<w:hyperlink r:id=\"rIdFile\">"),
            "{document}"
        );
    }

    #[test]
    fn spliced_save_keeps_the_source_bytes_of_unchanged_paragraphs() {
        let original_document = concat!(
            "<w:document xmlns:w=\"http://schemas.openxmlformats.org/wordprocessingml/2006/main\" xmlns:w14=\"http://schemas.microsoft.com/office/word/2010/wordml\"><w:body>",
            "<w:p w14:paraId=\"0000000A\" w:rsidR=\"00AB12CD\"><w:r><w:t>keep</w:t></w:r></w:p>",
            "\n  ",
            "<w:p w14:paraId=\"0000000B\"><w:r><w:t>old</w:t></w:r></w:p>",
            "</w:body></w:document>"
        );
        let original = base_package(original_document);
        let save = |sha256: String| {
            let mut keep = text_paragraph("keep", Some("0000000A"));
            keep["sourceOrdinal"] = json!(0);
            let mut edited = text_paragraph("edited", Some("0000000B"));
            edited["sourceOrdinal"] = json!(1);
            let request: S13SaveRequest = serde_json::from_value(json!({
                "determinism": determinism(),
                "document": { "content": [keep, edited] },
                "options": { "updateModifiedDate": false },
                "paragraphIds": { "splicedParts": [{
                    "part": "word/document.xml",
                    "sha256": sha256,
                    "paragraphs": [0, 1],
                    "changed": [1]
                }] }
            }))
            .expect("request");
            write_docx_s13(request, &original).map(|saved| {
                String::from_utf8(part_map(&saved)["word/document.xml"].clone()).unwrap()
            })
        };
        let spliced = save(format!(
            "{:x}",
            Sha256::digest(original_document.as_bytes())
        ))
        .unwrap();
        let edited_start = original_document
            .find("<w:p w14:paraId=\"0000000B\">")
            .unwrap();
        assert!(spliced.starts_with(&original_document[..edited_start]));
        assert!(spliced.ends_with("</w:body></w:document>"));
        assert!(spliced.contains("<w:t>edited</w:t>"));
        assert!(!spliced.contains("old"));
        let error = save("0".repeat(64)).unwrap_err().to_string();
        assert!(error.contains("[SOURCE_DIGEST_MISMATCH]"), "{error}");
    }

    const SPLICED_ROOT: &str = "xmlns:w=\"http://schemas.openxmlformats.org/wordprocessingml/2006/main\" xmlns:w14=\"http://schemas.microsoft.com/office/word/2010/wordml\"";
    const KEPT_COMMENT: &str = "<w:commentRangeStart w:id=\"7\"/><w:r><w:t>keep</w:t></w:r><w:commentRangeEnd w:id=\"7\"/>";

    /// Paragraph 0 holding `kept` and paragraph 1 reading `old`, with the paragraph IDs `ids`.
    fn spliced_paragraphs(kept: &str, ids: [&str; 2]) -> String {
        let [kept_id, old_id] = ids;
        format!(
            "<w:p w14:paraId=\"{kept_id}\">{kept}</w:p><w:p w14:paraId=\"{old_id}\"><w:r><w:t>old</w:t></w:r></w:p>"
        )
    }

    /// A save of `document` with its paragraph 1 edited, and of `header`, when given, as the
    /// default header with its paragraph 1 edited too, both spliced into their source.
    fn spliced_save(document: &str, header: Option<&str>) -> IndexMap<String, Vec<u8>> {
        let mut parts = part_map(&base_package(document));
        let digest = |xml: &str| format!("{:x}", Sha256::digest(xml.as_bytes()));
        let paragraph = |text: &str, para_id: &str, ordinal: u32| {
            let mut paragraph = text_paragraph(text, Some(para_id));
            paragraph["sourceOrdinal"] = json!(ordinal);
            paragraph
        };
        let spliced = |part: &str, xml: &str| json!({ "part": part, "sha256": digest(xml), "paragraphs": [0, 1], "changed": [1] });
        let mut request = json!({
            "determinism": determinism(),
            "document": { "content": [
                paragraph("keep", "0000000A", 0),
                paragraph("edited", "0000000B", 1)
            ] },
            "options": { "updateModifiedDate": false },
            "paragraphIds": { "splicedParts": [spliced("word/document.xml", document)] }
        });
        if let Some(header) = header {
            parts.insert("word/header1.xml".to_owned(), header.as_bytes().to_vec());
            request["headerEntries"] = json!([["rIdHeader", {
                "type": "header", "hdrFtrType": "default",
                "content": [paragraph("keep", "0000000C", 0), paragraph("edited", "0000000D", 1)]
            }]]);
            request["relationshipEntries"] = json!([["rIdHeader", {
                "id": "rIdHeader", "type": relationship_types::HEADER, "target": "header1.xml"
            }]]);
            request["paragraphIds"]["splicedParts"]
                .as_array_mut()
                .unwrap()
                .push(spliced("word/header1.xml", header));
        }
        let original = ooxml_opc::rezip_parts(&parts.into_iter().collect::<Vec<_>>()).unwrap();
        let request: S13SaveRequest = serde_json::from_value(request).expect("request");
        part_map(&write_docx_s13(request, &original).expect("save"))
    }

    fn held_comment_searches() -> usize {
        HELD_COMMENT_SEARCHES.with(std::cell::Cell::get)
    }

    fn reference_after_range(changed: u32) -> (S13SaveRequest, Vec<u8>) {
        let body = spliced_paragraphs(KEPT_COMMENT, ["0000000A", "0000000B"]).replace(
            "<w:t>old</w:t>",
            r#"<w:t>old</w:t><w:commentReference w:id="7"/>"#,
        );
        let document = format!("<w:document {SPLICED_ROOT}><w:body>{body}</w:body></w:document>");
        let (first, second) = if changed == 0 {
            ("edited", "old")
        } else {
            ("keep", "edited")
        };
        let request = serde_json::from_value(json!({
            "determinism": determinism(),
            "document": { "comments": [{"id": 7, "author": "Ada", "content": []}], "content": [
                {"type": "paragraph", "paraId": "0000000A", "sourceOrdinal": 0, "content": [
                    {"type": "commentRangeStart", "id": 7},
                    {"type": "run", "content": [{"type": "text", "text": first}]},
                    {"type": "commentRangeEnd", "id": 7}
                ]},
                {"type": "paragraph", "paraId": "0000000B", "sourceOrdinal": 1, "content": [
                    {"type": "run", "content": [
                        {"type": "text", "text": second}, {"type": "commentReference", "id": 7}
                    ]}
                ]}
            ] },
            "options": { "updateModifiedDate": false },
            "paragraphIds": { "splicedParts": [{
                "part": "word/document.xml",
                "sha256": format!("{:x}", Sha256::digest(document.as_bytes())),
                "paragraphs": [0, 1], "changed": [changed]
            }] }
        }))
        .unwrap();
        (request, base_package(&document))
    }

    #[test]
    fn an_edited_paragraph_keeps_the_only_reference_after_an_untouched_range_end() {
        let (request, original) = reference_after_range(1);
        let parts = ooxml_opc::unzip_parts(&original).unwrap();
        let (saved, _) =
            write_docx_s13_parts_with_complete_changes(request, &parts, Some(&original)).unwrap();
        let xml = String::from_utf8(part_map(&saved)["word/document.xml"].clone()).unwrap();
        assert!(xml.contains(&format!("{KEPT_COMMENT}</w:p>")), "{xml}");
        assert!(
            xml.contains(r#"<w:t>edited</w:t><w:commentReference w:id="7""#),
            "{xml}"
        );
        assert_eq!(xml.matches("<w:commentReference").count(), 1);
    }

    #[test]
    fn a_public_splice_request_still_moves_the_reference_to_the_range_end() {
        let (request, original) = reference_after_range(1);
        let saved = write_docx_s13(request, &original).unwrap();
        let xml = String::from_utf8(part_map(&saved)["word/document.xml"].clone()).unwrap();
        let (first, second) = xml.split_once("</w:p>").unwrap();
        assert!(first.contains(r#"<w:commentReference w:id="7""#), "{xml}");
        assert!(second.contains("<w:t>edited</w:t>"), "{xml}");
        assert!(!second.contains("<w:commentReference"), "{xml}");
    }

    fn assert_matches_public_save(request: S13SaveRequest, original: &[u8]) -> String {
        let parts = ooxml_opc::unzip_parts(original).unwrap();
        let (expected, report) =
            write_docx_s13_parts_with_report(request.clone(), &parts, Some(original)).unwrap();
        let (saved, actual) =
            write_docx_s13_parts_with_complete_changes(request, &parts, Some(original)).unwrap();
        assert_eq!(saved, expected);
        assert_eq!(actual.warnings, report.warnings);
        assert_eq!(actual.kept_unchanged, report.kept_unchanged);
        assert_eq!(
            serde_json::to_value(actual.kept_paragraphs).unwrap(),
            serde_json::to_value(report.kept_paragraphs).unwrap()
        );
        assert_eq!(
            serde_json::to_value(actual.structure_dropped).unwrap(),
            serde_json::to_value(report.structure_dropped).unwrap()
        );
        String::from_utf8(part_map(&saved)["word/document.xml"].clone()).unwrap()
    }

    #[test]
    fn an_edited_range_does_not_duplicate_a_reference_in_an_untouched_paragraph() {
        let (request, original) = reference_after_range(0);
        let xml = assert_matches_public_save(request, &original);
        let (first, second) = xml.split_once("</w:p>").unwrap();
        assert!(first.contains("<w:t>edited</w:t>"), "{xml}");
        assert!(first.contains(r#"<w:commentReference w:id="7""#), "{xml}");
        assert!(!second.contains("<w:commentReference"), "{xml}");
    }

    #[test]
    fn a_range_and_its_only_reference_split_between_body_and_header_match_the_public_save() {
        let range = format!(r#"<w:p w14:paraId="0000000A">{KEPT_COMMENT}</w:p>"#);
        let reference = r#"<w:p w14:paraId="0000000B"><w:r><w:t>old</w:t><w:commentReference w:id="7"/></w:r></w:p>"#;
        for (body, header, range_in_body) in [
            (range.as_str(), reference, true),
            (reference, range.as_str(), false),
        ] {
            let document =
                format!("<w:document {SPLICED_ROOT}><w:body>{body}</w:body></w:document>");
            let header = format!("<w:hdr {SPLICED_ROOT}>{header}</w:hdr>");
            let mut parts = ooxml_opc::unzip_parts(&base_package(&document)).unwrap();
            parts.push(("word/header1.xml".to_owned(), header.as_bytes().to_vec()));
            let original = ooxml_opc::rezip_parts(&parts).unwrap();
            for edit_range in [true, false] {
                let text = if edit_range { "edited" } else { "keep" };
                let range = json!({
                    "type": "paragraph", "paraId": "0000000A", "sourceOrdinal": 0,
                    "content": [
                        {"type": "commentRangeStart", "id": 7},
                        {"type": "run", "content": [{"type": "text", "text": text}]},
                        {"type": "commentRangeEnd", "id": 7}
                    ]
                });
                let content = if edit_range {
                    json!([{"type": "text", "text": "old"}, {"type": "commentReference", "id": 7}])
                } else {
                    json!([{"type": "text", "text": "edited"}])
                };
                let reference = json!({
                    "type": "paragraph", "paraId": "0000000B", "sourceOrdinal": 0,
                    "content": [{"type": "run", "content": content}]
                });
                let (body, hdr) = if range_in_body {
                    (range, reference)
                } else {
                    (reference, range)
                };
                let edit_body = edit_range == range_in_body;
                let splice = |part: &str, xml: &str, edited: bool| {
                    let changed = if edited { vec![0] } else { vec![] };
                    json!({
                        "part": part, "sha256": format!("{:x}", Sha256::digest(xml.as_bytes())),
                        "paragraphs": [0], "changed": changed
                    })
                };
                let request = serde_json::from_value(json!({
                    "determinism": determinism(),
                    "document": {
                        "comments": [{"id": 7, "author": "Ada", "content": []}],
                        "content": [body]
                    },
                    "headerEntries": [["rIdHeader", {
                        "type": "header", "hdrFtrType": "default",
                        "content": [hdr]
                    }]],
                    "relationshipEntries": [["rIdHeader", {
                        "id": "rIdHeader", "type": relationship_types::HEADER,
                        "target": "header1.xml"
                    }]],
                    "options": { "updateModifiedDate": false },
                    "paragraphIds": { "splicedParts": [
                        splice("word/document.xml", &document, edit_body),
                        splice("word/header1.xml", &header, !edit_body)
                    ] }
                }))
                .unwrap();
                assert_matches_public_save(request, &original);
            }
        }
    }

    #[test]
    fn a_whole_part_after_a_failed_splice_normalizes_every_comment_reference() {
        let (mut request, original) = reference_after_range(1);
        let document = String::from_utf8(part_map(&original)["word/document.xml"].clone())
            .unwrap()
            .replace(
                "<w:r><w:t>old</w:t>",
                "<w:sdt><w:sdtContent><w:r><w:t>old</w:t></w:r></w:sdtContent></w:sdt><w:r>",
            );
        request.paragraph_ids.as_mut().unwrap().spliced_parts[0].sha256 =
            format!("{:x}", Sha256::digest(document.as_bytes()));
        let xml = assert_matches_public_save(request, &base_package(&document));
        let (first, second) = xml.split_once("</w:p>").unwrap();
        assert!(first.contains("<w:commentReference"), "{xml}");
        assert!(!second.contains("<w:sdt"), "{xml}");
        assert!(second.contains("<w:t>edited</w:t>"), "{xml}");
        assert!(!second.contains("<w:commentReference"), "{xml}");
    }

    #[test]
    fn a_paragraph_carrying_a_removed_field_end_normalizes_its_comment_references() {
        let reference = r#"<w:r><w:commentReference w:id="7"/></w:r>"#;
        let document = format!(
            r#"<w:document {SPLICED_ROOT}><w:body>
            <w:p w14:paraId="0000000A"><w:r><w:fldChar w:fldCharType="begin"/></w:r><w:r><w:instrText>TOC</w:instrText></w:r><w:r><w:fldChar w:fldCharType="separate"/></w:r></w:p>
            <w:p w14:paraId="0000000B">{KEPT_COMMENT}{reference}{reference}</w:p>
            <w:p w14:paraId="0000000C"><w:r><w:fldChar w:fldCharType="end"/></w:r></w:p>
            </w:body></w:document>"#
        );
        let request = serde_json::from_value(json!({
            "determinism": determinism(),
            "document": { "content": [
                {"type": "paragraph", "paraId": "0000000A", "sourceOrdinal": 0, "content": [{
                    "type": "complexField", "instruction": "TOC", "fieldType": "TOC",
                    "fieldCode": [], "fieldResult": [], "structuredResult": {"blockCount": 1}
                }]},
                {"type": "paragraph", "paraId": "0000000B", "sourceOrdinal": 1, "content": [
                    {"type": "commentRangeStart", "id": 7},
                    {"type": "run", "content": [{"type": "text", "text": "keep"}]},
                    {"type": "commentRangeEnd", "id": 7},
                    {"type": "run", "content": [{"type": "commentReference", "id": 7}]},
                    {"type": "run", "content": [{"type": "commentReference", "id": 7}]}
                ]}
            ] },
            "options": { "updateModifiedDate": false },
            "paragraphIds": { "splicedParts": [{
                "part": "word/document.xml",
                "sha256": format!("{:x}", Sha256::digest(document.as_bytes())),
                "paragraphs": [0, 1], "removed": [2]
            }] }
        }))
        .unwrap();
        let xml = assert_matches_public_save(request, &base_package(&document));
        let (_, second) = xml.split_once("</w:p>").unwrap();
        assert_eq!(xml.matches("</w:p>").count(), 2, "{xml}");
        assert!(second.contains(r#"w:fldCharType="end""#), "{xml}");
        assert_eq!(xml.matches("<w:commentReference").count(), 1, "{xml}");
    }

    #[test]
    fn a_spliced_save_of_a_part_without_comment_markers_never_looks_for_those_its_model_holds() {
        HELD_COMMENT_SEARCHES.with(|searches| searches.set(0));
        let body = spliced_paragraphs("<w:r><w:t>keep</w:t></w:r>", ["0000000A", "0000000B"]);
        let document = format!("<w:document {SPLICED_ROOT}><w:body>{body}</w:body></w:document>");
        let saved = spliced_save(&document, None);
        let xml = String::from_utf8(saved["word/document.xml"].clone()).unwrap();
        assert!(xml.contains("<w:t>edited</w:t>"), "{xml}");
        assert_eq!(held_comment_searches(), 0);
    }

    #[test]
    fn a_spliced_save_looks_for_the_comment_markers_its_model_holds_once_for_all_its_parts() {
        HELD_COMMENT_SEARCHES.with(|searches| searches.set(0));
        let body = spliced_paragraphs(KEPT_COMMENT, ["0000000A", "0000000B"]);
        let document = format!("<w:document {SPLICED_ROOT}><w:body>{body}</w:body></w:document>");
        let header = format!(
            "<w:hdr {SPLICED_ROOT}>{}</w:hdr>",
            spliced_paragraphs(KEPT_COMMENT, ["0000000C", "0000000D"])
        );
        let saved = spliced_save(&document, Some(&header));
        for part in ["word/document.xml", "word/header1.xml"] {
            let xml = String::from_utf8(saved[part].clone()).unwrap();
            assert!(xml.contains("<w:t>edited</w:t>"), "{part}: {xml}");
        }
        assert_eq!(held_comment_searches(), 1);
    }

    fn section_save(
        source: &[u8],
        change: impl FnOnce(&mut crate::s9::S9DocumentBodyWire),
    ) -> Vec<u8> {
        let parsed = crate::parse_docx_s9_wire(source, Default::default()).expect("parse");
        let mut document = parsed.document.package.document;
        change(&mut document);
        document.sections = None;
        let request: S13SaveRequest = serde_json::from_value(json!({
            "determinism": determinism(),
            "document": document,
            "options": { "updateModifiedDate": false }
        }))
        .expect("request");
        write_docx_s13(request, source).expect("save")
    }

    fn section_document(section: &str) -> String {
        format!(
            r#"<w:document xmlns:w="{}"><w:body><w:p><w:r><w:t>Text</w:t></w:r></w:p><w:sectPr>{section}</w:sectPr></w:body></w:document>"#,
            namespaces::W
        )
    }

    fn final_section(
        document: &mut crate::s9::S9DocumentBodyWire,
    ) -> &mut crate::section::SectionProperties {
        document.final_section_properties.get_or_insert_default()
    }

    #[test]
    fn different_even_pages_are_saved_in_a_new_settings_part() {
        let section = "<w:pgSz w:w=\"12000\"/><w:noEndnote/>";
        let source = base_package(&section_document(section));
        let on = section_save(&source, |document| {
            final_section(document).even_and_odd_headers = Some(true);
        });
        let parts = part_map(&on);
        let text = |path: &str| String::from_utf8(parts[path].clone()).unwrap();
        assert!(text("word/settings.xml").ends_with("><w:evenAndOddHeaders/></w:settings>"));
        assert!(text("[Content_Types].xml").contains(&format!(
            r#"PartName="/word/settings.xml" ContentType="{SETTINGS_CONTENT_TYPE}""#
        )));
        assert!(text("word/_rels/document.xml.rels").contains(&format!(
            r#"Type="{}" Target="settings.xml""#,
            relationship_types::SETTINGS
        )));
        assert!(text("word/document.xml").contains(&format!("<w:sectPr>{section}</w:sectPr>")));

        let again = section_save(&on, |document| {
            final_section(document).even_and_odd_headers = Some(true);
        });
        assert_eq!(part_map(&again), parts);
        let off = section_save(&on, |document| {
            final_section(document).even_and_odd_headers = Some(false);
        });
        assert!(part_map(&off)["word/settings.xml"].ends_with(b"\"></w:settings>"));
    }

    fn save_even_pages(
        edit: impl FnOnce(&mut IndexMap<String, String>),
    ) -> IndexMap<String, String> {
        let text = |parts: IndexMap<String, Vec<u8>>| -> IndexMap<String, String> {
            parts
                .into_iter()
                .map(|(path, bytes)| (path, String::from_utf8_lossy(&bytes).into_owned()))
                .collect()
        };
        let mut parts = text(part_map(&base_package(&section_document(""))));
        edit(&mut parts);
        let parts: Vec<_> = parts
            .into_iter()
            .map(|(path, xml)| (path, xml.into_bytes()))
            .collect();
        let source = ooxml_opc::rezip_parts(&parts).unwrap();
        text(part_map(&section_save(&source, |document| {
            final_section(document).even_and_odd_headers = Some(true);
        })))
    }

    #[test]
    fn the_settings_are_linked_from_a_main_document_in_a_subfolder() {
        let saved = save_even_pages(|parts| {
            for (from, to) in [
                ("word/document.xml", "word/sub/document.xml"),
                (
                    "word/_rels/document.xml.rels",
                    "word/sub/_rels/document.xml.rels",
                ),
            ] {
                let xml = parts.shift_remove(from).unwrap();
                parts.insert(to.to_owned(), xml);
            }
            for path in ["_rels/.rels", "[Content_Types].xml"] {
                parts[path] = parts[path].replace("word/document.xml", "word/sub/document.xml");
            }
        });
        assert!(saved["word/settings.xml"].contains("<w:evenAndOddHeaders/>"));
        assert!(
            saved["word/sub/_rels/document.xml.rels"].contains(r#"Target="/word/settings.xml""#)
        );
    }

    #[test]
    fn settings_without_a_relationship_are_linked_once_edited() {
        let settings = format!(
            r#"<w:settings xmlns:w="{}"><w:compat/></w:settings>"#,
            namespaces::W
        );
        let saved = save_even_pages(|parts| {
            parts.insert("word/settings.xml".to_owned(), settings.clone());
        });
        assert!(saved["word/settings.xml"].contains("<w:evenAndOddHeaders/><w:compat/>"));
        assert!(saved["word/_rels/document.xml.rels"].contains(r#"Target="settings.xml""#));
        assert!(saved["[Content_Types].xml"].contains(r#"PartName="/word/settings.xml""#));

        let linked = format!(
            "<p:Relationships xmlns:p='http://schemas.openxmlformats.org/package/2006/relationships'><p:Relationship Id='rId1' Type='{}' Target='settings.xml'/></p:Relationships>",
            relationship_types::SETTINGS
        );
        let saved = save_even_pages(|parts| {
            parts.insert("word/settings.xml".to_owned(), settings);
            parts["word/_rels/document.xml.rels"] = linked.clone();
        });
        assert!(saved["word/settings.xml"].contains("<w:evenAndOddHeaders/>"));
        assert_eq!(saved["word/_rels/document.xml.rels"], linked);
    }

    #[test]
    fn different_even_pages_leave_the_section_when_it_is_written() {
        let wrong = "<w:pgSz w:w=\"12000\"/><w:evenAndOddHeaders/>";
        let source = base_package(&section_document(wrong));
        let mut read = None;
        let unchanged = part_map(&section_save(&source, |document| {
            read = final_section(document).even_and_odd_headers;
        }));
        assert_eq!(read, Some(true));
        assert!(!unchanged.contains_key("word/settings.xml"));
        assert!(
            std::str::from_utf8(&unchanged["word/document.xml"])
                .unwrap()
                .contains(wrong)
        );

        let changed = part_map(&section_save(&source, |document| {
            final_section(document).page_width = Some(13000.0);
        }));
        let document = std::str::from_utf8(&changed["word/document.xml"]).unwrap();
        assert!(document.contains("w:w=\"13000\"") && !document.contains("evenAndOdd"));
        assert!(changed["word/settings.xml"].ends_with(b"<w:evenAndOddHeaders/></w:settings>"));
    }

    fn save_first_note(settings: &str, styles: Option<&str>) -> IndexMap<String, Vec<u8>> {
        save_first_note_in(settings, styles, |_| {})
    }

    fn save_first_note_in(
        settings: &str,
        styles: Option<&str>,
        edit: impl FnOnce(&mut IndexMap<String, Vec<u8>>),
    ) -> IndexMap<String, Vec<u8>> {
        let mut parts = part_map(&base_package(&format!(
            r#"<w:document xmlns:w="{}"><w:body><w:p/></w:body></w:document>"#,
            namespaces::W
        )));
        let relate = |name: &str| {
            format!(
                r#"<Relationship Id="{name}" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/{name}" Target="{name}.xml"/>"#
            )
        };
        let mut related = relate("settings");
        let part = |root: &str, children: &str| {
            format!(
                r#"<w:{root} xmlns:w="{}">{children}</w:{root}>"#,
                namespaces::W
            )
            .into_bytes()
        };
        parts.insert("word/settings.xml".to_owned(), part("settings", settings));
        if let Some(styles) = styles {
            related.push_str(&relate("styles"));
            parts.insert("word/styles.xml".to_owned(), part("styles", styles));
        }
        parts.insert(
            "word/_rels/document.xml.rels".to_owned(),
            format!(r#"<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">{related}</Relationships>"#).into_bytes(),
        );
        edit(&mut parts);
        let original = ooxml_opc::rezip_parts(&parts.into_iter().collect::<Vec<_>>()).unwrap();
        let run = |style: &str, content: serde_json::Value| json!({ "type": "run", "formatting": { "styleId": style }, "content": [content] });
        let request: S13SaveRequest = serde_json::from_value(json!({
            "determinism": determinism(),
            "document": { "content": [{
                "type": "paragraph",
                "content": [run("FootnoteReference", json!({ "type": "footnoteRef", "id": 1 }))]
            }] },
            "footnotes": [{ "type": "footnote", "id": 1, "noteType": "normal", "content": [{
                "type": "paragraph",
                "formatting": { "styleId": "FootnoteText" },
                "content": [run("FootnoteReference", json!({ "type": "footnoteRefMark" }))]
            }] }],
            "options": { "updateModifiedDate": false }
        }))
        .expect("request");
        part_map(&write_docx_s13(request, &original).expect("save"))
    }

    #[test]
    fn a_first_footnote_brings_its_part_separators_settings_and_styles() {
        let normal = r#"<w:style w:type="paragraph" w:default="1" w:styleId="Standaard"><w:name w:val="Normal"/></w:style>"#;
        let saved = save_first_note(r#"<w:zoom w:percent="90"/><w:compat/>"#, Some(normal));
        let text = |path: &str| std::str::from_utf8(&saved[path]).unwrap();
        let notes = text("word/footnotes.xml");
        let position = |value: &str| {
            notes
                .find(value)
                .unwrap_or_else(|| panic!("{value}: {notes}"))
        };
        assert!(
            position(r#"<w:footnote w:type="separator" w:id="-1">"#)
                < position(r#"<w:footnote w:type="continuationSeparator" w:id="0">"#)
        );
        assert!(position("<w:continuationSeparator/>") < position(r#"<w:footnote w:id="1">"#));
        assert!(text("[Content_Types].xml").contains(&format!(
            r#"PartName="/word/footnotes.xml" ContentType="{}""#,
            FOOTNOTES.content_type
        )));
        assert_eq!(
            text("word/_rels/document.xml.rels")
                .matches(r#"/relationships/footnotes" Target="footnotes.xml""#)
                .count(),
            1
        );
        assert!(text("word/settings.xml").contains(
            r#"<w:zoom w:percent="90"/><w:footnotePr><w:footnote w:id="-1"/><w:footnote w:id="0"/></w:footnotePr><w:compat/>"#
        ));
        let styles = text("word/styles.xml");
        assert!(styles.contains(r#"w:styleId="FootnoteText"><w:name w:val="footnote text"/><w:basedOn w:val="Standaard"/>"#));
        assert!(styles.contains(
            r#"w:styleId="FootnoteReference"><w:name w:val="footnote reference"/><w:uiPriority"#
        ));
        crate::parse_docx_s9_wire(
            &ooxml_opc::rezip_parts(&saved.into_iter().collect::<Vec<_>>()).unwrap(),
            Default::default(),
        )
        .expect("reopen");
    }

    #[test]
    fn a_first_footnote_is_linked_from_a_main_document_in_a_subfolder() {
        let saved = save_first_note_in("", None, |parts| {
            for (from, to) in [
                ("word/document.xml", "word/sub/document.xml"),
                (
                    "word/_rels/document.xml.rels",
                    "word/sub/_rels/document.xml.rels",
                ),
            ] {
                let bytes = parts.shift_remove(from).unwrap();
                parts.insert(to.to_owned(), bytes);
            }
            for path in ["_rels/.rels", "[Content_Types].xml"] {
                parts[path] = std::str::from_utf8(&parts[path])
                    .unwrap()
                    .replace("word/document.xml", "word/sub/document.xml")
                    .into_bytes();
            }
        });
        let related = std::str::from_utf8(&saved["word/sub/_rels/document.xml.rels"]).unwrap();
        for path in ["word/footnotes.xml", "word/styles.xml"] {
            assert!(saved.contains_key(path), "{path}");
            assert!(
                related.contains(&format!(r#"Target="/{path}""#)),
                "{related}"
            );
        }
    }

    #[test]
    fn a_first_footnote_is_saved_whatever_form_the_part_links_have() {
        for (name, renamed) in [
            ("settings", false),
            ("styles", false),
            ("styles", true),
            ("footnotes", false),
        ] {
            let authored = format!(r#"Target="{name}.xml""#);
            for link in [
                format!(r#"Target="{}.xml""#, name.to_uppercase()),
                format!(r#"Target="../../{name}.xml""#),
                format!(r#"TargetMode="External" Target="https://example.com/{name}.xml""#),
                r#"Target="""#.to_owned(),
            ] {
                let saved = save_first_note_in("", Some(""), |parts| {
                    if renamed {
                        let styles = parts.swap_remove("word/styles.xml").unwrap();
                        parts.insert("word/Styles.xml".to_owned(), styles);
                    }
                    let related = &mut parts["word/_rels/document.xml.rels"];
                    let mut xml = String::from_utf8(related.clone()).unwrap();
                    if name == "footnotes" {
                        let notes = relationship_types::FOOTNOTES;
                        xml = xml.replace(
                            "</Relationships>",
                            &format!(
                                r#"<Relationship Id="notes" Type="{notes}" {authored}/></Relationships>"#
                            ),
                        );
                    }
                    *related = xml.replace(&authored, &link).into_bytes();
                });
                let text = |path: &str| std::str::from_utf8(&saved[path]).unwrap();
                assert!(text("word/footnotes.xml").contains(r#"<w:footnote w:id="1">"#));
                let styles: Vec<_> = saved
                    .keys()
                    .filter(|path| path.eq_ignore_ascii_case("word/styles.xml"))
                    .collect();
                assert_eq!(styles.len(), 1, "{link}");
                assert!(text(styles[0]).contains(r#"w:styleId="FootnoteText""#));
            }
        }
    }

    #[test]
    fn a_first_footnote_follows_the_spelling_of_the_package_parts() {
        let types = "<ct:Types xmlns:ct='http://schemas.openxmlformats.org/package/2006/content-types'><ct:Default Extension='xml' ContentType='application/xml'/><ct:Default Extension='rels' ContentType='application/vnd.openxmlformats-package.relationships+xml'/><ct:Override PartName='/word/styles.xml' ContentType='application/xml'/></ct:Types>";
        let related = "<p:Relationships xmlns:p='http://schemas.openxmlformats.org/package/2006/relationships'><p:Relationship Id='rId7' Type='http://schemas.openxmlformats.org/officeDocument/2006/relationships/settings' Target='settings.xml'/></p:Relationships>";
        let saved = save_first_note_in("", Some(""), |parts| {
            parts.insert("[Content_Types].xml".to_owned(), types.into());
            parts.insert("word/_rels/document.xml.rels".to_owned(), related.into());
        });
        let text = |path: &str| std::str::from_utf8(&saved[path]).unwrap();
        assert_eq!(
            text("[Content_Types].xml"),
            types.replace(
                "</ct:Types>",
                &format!(
                    r#"<ct:Override PartName="/word/footnotes.xml" ContentType="{}"/></ct:Types>"#,
                    FOOTNOTES.content_type
                )
            )
        );
        assert_eq!(
            text("word/_rels/document.xml.rels"),
            related.replace(
                "</p:Relationships>",
                &format!(
                    r#"<p:Relationship Id="rId8" Type="{}" Target="footnotes.xml"/><p:Relationship Id="rId9" Type="{}" Target="styles.xml"/></p:Relationships>"#,
                    relationship_types::FOOTNOTES,
                    relationship_types::STYLES
                )
            )
        );
        assert!(text("word/settings.xml").contains(r#"<w:footnote w:id="-1"/>"#));
    }

    #[test]
    fn note_styles_under_another_id_become_the_base_of_the_ids_in_use() {
        let own = concat!(
            r#"<w:style w:type="paragraph" w:styleId="Voetnoottekst"><w:name w:val="footnote text"/></w:style>"#,
            r#"<w:style w:type="character" w:styleId="Voetnootmarkering"><w:name w:val="Footnote Reference"/></w:style>"#
        );
        let saved = save_first_note("", Some(own));
        let styles = std::str::from_utf8(&saved["word/styles.xml"]).unwrap();
        assert!(styles.contains(own));
        for (id, base) in [
            ("FootnoteText", "Voetnoottekst"),
            ("FootnoteReference", "Voetnootmarkering"),
        ] {
            assert!(
                styles.contains(&format!(
                    r#"w:styleId="{id}"><w:name w:val="{id}"/><w:basedOn w:val="{base}"/>"#
                )),
                "{styles}"
            );
        }
        assert_eq!(styles.matches("<w:vertAlign").count(), 0);
    }

    #[test]
    fn note_styles_escape_the_id_of_the_default_style() {
        let normal = r#"<w:style w:type="paragraph" w:default="&#49;" w:styleId='A"&amp;B'><w:name w:val="Normal"/></w:style>"#;
        let saved = save_first_note("", Some(normal));
        let styles = std::str::from_utf8(&saved["word/styles.xml"]).unwrap();
        assert!(
            styles.contains(r#"<w:basedOn w:val="A&quot;&amp;B"/>"#),
            "{styles}"
        );
    }

    #[test]
    fn a_first_footnote_keeps_the_settings_and_styles_there_are() {
        let own = concat!(
            r#"<w:style w:type="paragraph" w:styleId="FootnoteText"><w:name w:val="footnote text"/></w:style>"#,
            r#"<w:style w:type="character" w:styleId="FootnoteReference"><w:name w:val="footnote reference"/></w:style>"#
        );
        let saved = save_first_note(
            r#"<w:footnotePr><w:numFmt w:val="lowerRoman"/></w:footnotePr>"#,
            Some(own),
        );
        let text = |path: &str| std::str::from_utf8(&saved[path]).unwrap();
        assert_eq!(text("word/styles.xml").matches("<w:style ").count(), 2);
        assert!(text("word/settings.xml").contains(
            r#"<w:footnotePr><w:numFmt w:val="lowerRoman"/><w:footnote w:id="-1"/><w:footnote w:id="0"/></w:footnotePr>"#
        ));
        let bare = save_first_note("", None);
        assert!(
            std::str::from_utf8(&bare["word/styles.xml"])
                .unwrap()
                .contains(r#"w:styleId="FootnoteText""#)
        );
        assert!(
            std::str::from_utf8(&bare["[Content_Types].xml"])
                .unwrap()
                .contains(r#"PartName="/word/styles.xml""#)
        );
    }

    #[test]
    fn selective_save_counts_block_controls_in_table_cells() {
        let document = concat!(
            "<w:document xmlns:w=\"http://schemas.openxmlformats.org/wordprocessingml/2006/main\" xmlns:w14=\"http://schemas.microsoft.com/office/word/2010/wordml\"><w:body>",
            "<w:tbl><w:tblGrid><w:gridCol w:w=\"2000\"/></w:tblGrid><w:tr><w:tc>",
            "<w:sdt><w:sdtPr><w:tag w:val=\"cell\"/><w:text/></w:sdtPr><w:sdtContent>",
            "<w:p w14:paraId=\"AAAAAAAA\"><w:r><w:t>control</w:t></w:r></w:p>",
            "</w:sdtContent></w:sdt><w:p w14:paraId=\"CCCCCCCC\"/></w:tc></w:tr></w:tbl>",
            "<!-- opaque authored gap -->",
            "<w:p w14:paraId=\"BBBBBBBB\"><w:r><w:t>old</w:t></w:r></w:p>",
            "<w:sectPr/></w:body></w:document>"
        );
        let parsed =
            crate::parse_docx_s9_wire(&base_package(document), Default::default()).expect("parse");
        let table = serde_json::to_value(&parsed.document.package.document.content[0]).unwrap();
        let request: S13SaveRequest = serde_json::from_value(json!({
            "determinism": determinism(),
            "document": { "content": [table, text_paragraph("edited", Some("BBBBBBBB"))] },
            "options": { "updateModifiedDate": false },
            "selective": { "changedParaIds": ["BBBBBBBB"] }
        }))
        .expect("request");
        let mut context = SerializerContext::new(&request.determinism).unwrap();
        let patched = build_selective_document_xml(
            &request.document,
            document,
            &["BBBBBBBB".to_owned()],
            &mut context,
        )
        .unwrap()
        .expect("the census counts the control's paragraph");
        let unchanged = &document[..document.find("<w:p w14:paraId=\"BBBBBBBB\">").unwrap()];
        assert!(patched.starts_with(unchanged));
        assert!(patched.contains("<w:t>edited</w:t>"));
    }

    #[test]
    fn element_span_follows_element_children_lexically() {
        let xml = concat!(
            "<?xml version=\"1.0\"?><!-- lead --><w:document><w:body>",
            "<w:p a='>'><w:r><w:t>one</w:t></w:r></w:p>",
            "<!-- <w:p>not an element</w:p> --><![CDATA[<w:p/>]]>",
            "<w:p/>",
            "<w:tbl><w:tr><w:tc><w:p><w:r><w:t>cell</w:t></w:r></w:p></w:tc></w:tr></w:tbl>",
            "</w:body></w:document>"
        );
        let span = |path: &[u32]| element_span(xml, path).map(|range| &xml[range]);
        assert_eq!(
            span(&[0, 0]),
            Some("<w:p a='>'><w:r><w:t>one</w:t></w:r></w:p>")
        );
        assert_eq!(span(&[0, 1]), Some("<w:p/>"));
        assert_eq!(
            span(&[0, 2, 0, 0, 0]),
            Some("<w:p><w:r><w:t>cell</w:t></w:r></w:p>")
        );
        assert_eq!(span(&[0, 3]), None);
        assert_eq!(span(&[0, 1, 0]), None);
        assert_eq!(span(&[]), Some(&xml[xml.find("<w:document>").unwrap()..]));
    }

    #[test]
    fn mixed_section_save_preserves_raw_sections_in_rewritten_paragraphs() {
        let inline = "<w:sectPr xmlns:u='urn:opaque'><u:keep/><w:pgMar w:left='1440'/></w:sectPr>";
        let tail = "<w:p><w:r><w:t>Tail</w:t></w:r></w:p><w:sectPr xmlns:u='urn:opaque'><u:final/><w:pgSz w:w='12240'/></w:sectPr></w:body></w:document>";
        let document = format!(
            "<w:document xmlns:w=\"http://schemas.openxmlformats.org/wordprocessingml/2006/main\"><w:body><w:p><w:pPr>{inline}</w:pPr><w:r><w:t>Before</w:t></w:r></w:p>{tail}"
        );
        let original = base_package(&document);
        let request: S13SaveRequest = serde_json::from_value(json!({
            "determinism": determinism(),
            "document": {
                "content": [
                    {"type":"paragraph","sourceOrdinal":0,"sectionProperties":{"marginLeft":1440},"content":[{"type":"run","content":[{"type":"text","text":"After"}]}]},
                    {"type":"paragraph","sourceOrdinal":1,"content":[{"type":"run","content":[{"type":"text","text":"Tail"}]}]}
                ],
                "finalSectionProperties":{"pageWidth":14000}
            },
            "options": {"updateModifiedDate":false},
            "paragraphIds": {
                "sectionEdits":{"sha256":format!("{:x}", Sha256::digest(document.as_bytes())),"edits":[{"paragraph":null,"donor":null,"properties":{"pageWidth":14000}}]},
                "splicedParts":[{"part":"word/document.xml","sha256":format!("{:x}", Sha256::digest(document.as_bytes())),"paragraphs":[0,1],"changed":[0]}]
            }
        })).unwrap();
        let saved = write_docx_s13(request, &original).unwrap();
        let parts = ooxml_opc::unzip_parts(&saved).unwrap();
        let xml = std::str::from_utf8(
            &parts
                .iter()
                .find(|(path, _)| path == "word/document.xml")
                .unwrap()
                .1,
        )
        .unwrap();
        assert!(xml.contains(inline));
        assert!(xml.contains(">After<"));
        assert!(xml.ends_with(&tail.replace("w:w='12240'", "w:w='14000'")));
    }

    #[test]
    fn section_only_save_defeats_patched_parts_and_keeps_every_other_part() {
        let document = r#"<w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"><w:body><w:p a='kept'><w:r><w:t>Text</w:t></w:r></w:p><w:sectPr><w:pgSz w:w='12240' w:h='15840'/></w:sectPr></w:body></w:document>"#;
        let original = base_package(document);
        let request: S13SaveRequest = serde_json::from_value(json!({
            "determinism": determinism(), "document": { "content": [] },
            "options": { "updateModifiedDate": false },
            "paragraphIds": {
                "patchedParts": [{"part":"word/document.xml","paraIds":[]}],
                "sectionEdits": {"onlySections":true,"sha256":format!("{:x}", Sha256::digest(document.as_bytes())),"edits":[{"paragraph":null,"donor":null,"properties":{"pageWidth":15840,"pageHeight":12240,"orientation":"landscape"}}]}
            }
        })).unwrap();
        let saved = write_docx_s13(request, &original).unwrap();
        let before = ooxml_opc::unzip_parts(&original).unwrap();
        let after = ooxml_opc::unzip_parts(&saved).unwrap();
        assert_eq!(before.len(), after.len());
        for (path, bytes) in before {
            let actual = &after.iter().find(|(name, _)| name == &path).unwrap().1;
            if path == "word/document.xml" {
                assert_eq!(
                    std::str::from_utf8(actual).unwrap(),
                    document.replace(
                        "w:w='12240' w:h='15840'",
                        "w:w='15840' w:h='12240' w:orient=\"landscape\""
                    )
                );
            } else {
                assert_eq!(actual, &bytes, "{path}");
            }
        }
    }

    #[test]
    fn source_paragraph_save_compares_range_boundaries_by_namespace_and_id_value() {
        let save = |content: &str, model: serde_json::Value| {
            let w = crate::xml::namespaces::W;
            let xml = format!(
                r#"<w:document xmlns:w="{w}" xmlns:x="{w}"><w:body><w:p>{content}</w:p></w:body></w:document>"#
            );
            let request = serde_json::from_value(json!({
                "determinism": determinism(),
                "document": { "content": [model] },
                "options": { "updateModifiedDate": false },
                "selective": { "sourceParagraphs": {
                    "partSha256": format!("{:x}", Sha256::digest(xml.as_bytes())),
                    "paragraphs": [{ "path": [0, 0], "block": 0 }]
                }}
            }))
            .unwrap();
            write_docx_s13(request, &base_package(&xml))
        };
        let edited = || text_paragraph("edited", None);
        let marked = |id: u32| {
            let mut model = edited();
            let content = model["content"].as_array_mut().unwrap();
            content.insert(0, json!({ "type": "bookmarkStart", "id": id, "name": "a" }));
            content.push(json!({ "type": "bookmarkEnd", "id": id }));
            model
        };
        let start = r#"<x:permStart x:id='9' x:edGrp="everyone"/>"#;
        let lost = save(&format!("{start}<w:r><w:t>old</w:t></w:r>"), edited()).unwrap_err();
        assert!(lost.to_string().contains("permStart"));
        let lost = save(
            r#"<w:ins><x:customXmlInsRangeStart x:id="7"/></w:ins>"#,
            edited(),
        )
        .unwrap_err();
        assert!(lost.to_string().contains("customXmlInsRangeStart"));
        for uri in [
            crate::xml::namespaces::W14,
            "http://purl.oclc.org/ooxml/wordprocessingml/main",
        ] {
            let range = format!(r#"<y:customXmlConflictInsRangeStart xmlns:y="{uri}" w:id="8"/>"#);
            assert!(save(&range, edited()).is_err(), "{uri}");
        }
        let foreign = save(r#"<x:permStart xmlns:x="urn:other" x:id="9"/>"#, edited()).unwrap();
        let xml = String::from_utf8(part_map(&foreign)["word/document.xml"].clone()).unwrap();
        assert!(!xml.contains("permStart"));
        let padded = r#"<w:bookmarkStart w:id="05" w:name="a"/><w:bookmarkEnd w:id="05"/>"#;
        assert!(save(padded, marked(5)).is_ok());
        assert!(save(padded, marked(6)).is_err());
    }

    fn save_source_paragraph(content: &str, model: serde_json::Value) -> String {
        let xml = format!(
            r#"<w:document xmlns:w="{}"><w:body><w:p>{content}</w:p></w:body></w:document>"#,
            namespaces::W
        );
        let request = serde_json::from_value(json!({
            "determinism": determinism(),
            "document": { "content": [model] },
            "options": { "updateModifiedDate": false },
            "selective": { "sourceParagraphs": {
                "partSha256": format!("{:x}", Sha256::digest(xml.as_bytes())),
                "paragraphs": [{ "path": [0, 0], "block": 0 }]
            }}
        }))
        .unwrap();
        let saved = write_docx_s13(request, &base_package(&xml)).unwrap();
        String::from_utf8(part_map(&saved)["word/document.xml"].clone()).unwrap()
    }

    #[test]
    fn source_paragraph_save_refuses_a_prefix_the_source_does_not_declare() {
        let omml = "<m:oMath><m:r><m:t>x</m:t></m:r></m:oMath>";
        let save = |declared: &str| {
            let xml = format!(
                r#"<w:document xmlns:w="{}"{declared}><w:body><w:p/></w:body></w:document>"#,
                namespaces::W
            );
            let request = serde_json::from_value(json!({
                "determinism": determinism(),
                "document": { "content": [{ "type": "paragraph", "content": [
                    { "type": "mathEquation", "display": "inline", "ommlXml": omml }
                ]}]},
                "options": { "updateModifiedDate": false },
                "selective": { "sourceParagraphs": {
                    "partSha256": format!("{:x}", Sha256::digest(xml.as_bytes())),
                    "paragraphs": [{ "path": [0, 0], "block": 0 }]
                }}
            }))
            .unwrap();
            write_docx_s13(request, &base_package(&xml))
        };
        let math = r#" xmlns:m="http://schemas.openxmlformats.org/officeDocument/2006/math""#;
        let saved = part_map(&save(math).unwrap());
        assert!(String::from_utf8_lossy(&saved["word/document.xml"]).contains(omml));
        let refused = save("").unwrap_err().to_string();
        assert!(refused.contains(UNDECLARED_PREFIX));
    }

    #[test]
    fn source_paragraph_save_replaces_a_foreign_perm_start_beside_text() {
        let xml = save_source_paragraph(
            r#"<x:permStart xmlns:x="urn:other" w:id="7"/><w:r><w:t>old</w:t></w:r>"#,
            text_paragraph("edited", None),
        );
        assert!(xml.contains("<w:t>edited</w:t>"));
        assert!(!xml.contains("permStart"));
    }

    #[test]
    fn source_paragraph_save_uses_permission_markers_written_by_the_model_once() {
        let mut model = text_paragraph("edited", None);
        let content = model["content"].as_array_mut().unwrap();
        let start = r#"<w:permStart w:id="7" w:edGrp="everyone"/>"#;
        let end = r#"<w:permEnd w:id="7"/>"#;
        content.insert(0, json!({"type": "rawXml", "xml": start}));
        content.push(json!({"type": "rawXml", "xml": end}));
        let xml = save_source_paragraph(
            r#"<w:permStart w:id='7'/><w:r><w:t>old</w:t></w:r><w:permEnd w:id='7'/>"#,
            model,
        );
        assert!(xml.contains(&format!("{start}<w:r><w:t>edited</w:t></w:r>{end}")));
        assert_eq!(xml.matches("<w:perm").count(), 2);
    }

    #[test]
    fn source_paragraph_save_patches_only_the_addressed_spans() {
        use sha2::{Digest, Sha256};
        let document = concat!(
            "<w:document xmlns:w=\"http://schemas.openxmlformats.org/wordprocessingml/2006/main\" xmlns:w14=\"http://schemas.microsoft.com/office/word/2010/wordml\"><w:body>",
            "<w:p w14:paraId=\"AAAAAAAA\"><w:r><w:t xml:space=\"preserve\"> keep me </w:t></w:r></w:p>",
            "<!-- opaque authored gap -->",
            "<w:p w14:paraId=\"AAAAAAAA\"><w:pPr><w:jc w:val=\"center\"/></w:pPr><w:r><w:t>old</w:t></w:r></w:p>",
            "<w:p w:rsidR=\"00AB\"/>",
            "<w:sectPr/></w:body></w:document>"
        );
        let original = base_package(document);
        let digest = format!("{:x}", Sha256::digest(document.as_bytes()));
        let request = |digest: &str, paragraphs: serde_json::Value| -> S13SaveRequest {
            serde_json::from_value(json!({
                "determinism": determinism(),
                "document": {
                    "content": [
                        text_paragraph("model copy", Some("AAAAAAAA")),
                        text_paragraph("edited", Some("BBBBBBBB")),
                        text_paragraph("also edited", None)
                    ],
                    "comments": [{ "id": 1, "author": "A", "content": [] }]
                },
                "options": { "updateModifiedDate": false },
                "selective": {
                    "sourceParagraphs": { "partSha256": digest, "paragraphs": paragraphs }
                }
            }))
            .expect("request")
        };
        let saved = write_docx_s13(
            request(
                &digest,
                json!([{ "path": [0, 1], "block": 1 }, { "path": [0, 2], "block": 2 }]),
            ),
            &original,
        )
        .expect("source paragraph save");
        let before = part_map(&original);
        let after = part_map(&saved);
        assert_eq!(
            before.keys().collect::<Vec<_>>(),
            after.keys().collect::<Vec<_>>()
        );
        for (path, bytes) in &before {
            if path != "word/document.xml" {
                assert_eq!(&after[path], bytes, "{path}");
            }
        }
        let patched = String::from_utf8(after["word/document.xml"].clone()).unwrap();
        let old = "<w:p w14:paraId=\"AAAAAAAA\"><w:pPr><w:jc w:val=\"center\"/></w:pPr><w:r><w:t>old</w:t></w:r></w:p><w:p w:rsidR=\"00AB\"/>";
        let (prefix, suffix) = document.split_once(old).unwrap();
        assert!(patched.starts_with(prefix));
        assert!(patched.ends_with(suffix));
        assert_eq!(
            &patched[prefix.len()..patched.len() - suffix.len()],
            concat!(
                "<w:p w14:paraId=\"AAAAAAAA\"><w:pPr><w:jc w:val=\"center\"/></w:pPr>",
                "<w:r><w:t>edited</w:t></w:r></w:p>",
                "<w:p w:rsidR=\"00AB\"><w:r><w:t>also edited</w:t></w:r></w:p>"
            )
        );
        assert!(!patched.contains("model copy"));

        let refused = |digest: &str, paragraphs: serde_json::Value| {
            write_docx_s13(request(digest, paragraphs), &original).is_err()
        };
        assert!(refused(
            &"0".repeat(64),
            json!([{ "path": [0, 1], "block": 1 }])
        ));
        assert!(refused(&digest, json!([{ "path": [0, 2], "block": 1 }])));
        assert!(refused(&digest, json!([{ "path": [0, 3], "block": 3 }])));
        assert!(refused(
            &digest,
            json!([{ "path": [0, 1], "block": 1 }, { "path": [0, 1], "block": 1 }])
        ));
        let mut mixed = request(&digest, json!([]));
        mixed.selective.as_mut().unwrap().changed_para_ids = vec!["AAAAAAAA".to_owned()];
        assert!(write_docx_s13(mixed, &original).is_err());
    }

    #[test]
    fn bookmark_anchor_does_not_create_external_relationship() {
        let original = base_package(
            "<w:document xmlns:w=\"http://schemas.openxmlformats.org/wordprocessingml/2006/main\"><w:body/></w:document>",
        );
        let request: S13SaveRequest = serde_json::from_value(json!({
            "determinism": determinism(),
            "document": { "content": [{
                "type": "paragraph",
                "content": [{
                    "type": "hyperlink",
                    "href": "#inside",
                    "anchor": "inside",
                    "children": [{
                        "type": "run",
                        "content": [{ "type": "text", "text": "jump" }]
                    }]
                }]
            }] },
            "options": { "updateModifiedDate": false }
        }))
        .expect("request");
        let saved = write_docx_s13(request, &original).expect("save");
        let parts = part_map(&saved);
        let document = String::from_utf8_lossy(&parts["word/document.xml"]);
        let relationships = String::from_utf8_lossy(&parts["word/_rels/document.xml.rels"]);

        assert!(document.contains("w:anchor=\"inside\""));
        assert!(!relationships.contains(relationship_types::HYPERLINK));
    }

    #[test]
    fn chart_run_without_a_drawing_replays_the_source_part_placement() {
        let drawing = "<w:drawing><wp:inline><wp:extent cx=\"5486400\" cy=\"3200400\"/><wp:docPr id=\"1\" name=\"Chart 1\"/><a:graphic><a:graphicData uri=\"http://schemas.openxmlformats.org/drawingml/2006/chart\"><c:chart r:id=\"rIdChart1\"/></a:graphicData></a:graphic></wp:inline></w:drawing>";
        let original = base_package(&format!(
            "<w:document xmlns:w=\"http://schemas.openxmlformats.org/wordprocessingml/2006/main\"><w:body><w:p><w:r><w:t>old</w:t></w:r></w:p><w:p><w:r>{drawing}</w:r></w:p></w:body></w:document>"
        ));
        let request: S13SaveRequest = serde_json::from_value(json!({
            "determinism": determinism(),
            "document": { "content": [
                text_paragraph("new", None),
                {
                    "type": "paragraph",
                    "content": [{
                        "type": "run",
                        "content": [{
                            "type": "chart",
                            "chart": {
                                "type": "chart", "chartType": "column",
                                "rId": "rIdChart1", "path": "word/charts/chart1.xml",
                                "series": [], "plotGroups": []
                            }
                        }]
                    }]
                }
            ] },
            "options": { "updateModifiedDate": false }
        }))
        .expect("request");
        let (saved, warnings) = write_docx_s13_with_warnings(request, &original).expect("save");
        assert!(warnings.is_empty(), "{warnings:?}");
        let document = String::from_utf8(part_map(&saved)["word/document.xml"].clone()).unwrap();
        assert!(document.contains("<w:t>new</w:t>"));
        assert!(document.contains(drawing));
    }

    #[test]
    fn opaque_drawings_reference_missing_relationships_with_a_warning() {
        let original = base_package(
            "<w:document xmlns:w=\"http://schemas.openxmlformats.org/wordprocessingml/2006/main\"><w:body><w:p><w:r><w:t>old</w:t></w:r></w:p></w:body></w:document>",
        );
        let request: S13SaveRequest = serde_json::from_value(json!({
            "determinism": determinism(),
            "document": { "content": [
                text_paragraph("new", None),
                {
                    "type": "paragraph",
                    "content": [{
                        "type": "run",
                        "content": [{
                            "type": "opaqueDrawing",
                            "kind": "object",
                            "xml": "<w:object><o:OLEObject Type=\"Embed\" ProgID=\"Eq\" r:id=\"rIdOle\"/></w:object>"
                        }]
                    }]
                }
            ] },
            "options": { "updateModifiedDate": false }
        }))
        .expect("request");
        let (saved, warnings) = write_docx_s13_with_warnings(request, &original).expect("save");
        assert!(
            warnings.iter().any(|warning| warning.contains("rIdOle")),
            "{warnings:?}"
        );
        let document = String::from_utf8(part_map(&saved)["word/document.xml"].clone()).unwrap();
        assert!(document.contains("<w:t>new</w:t>"));
        assert!(document.contains("rIdOle"));
    }

    #[test]
    fn chart_run_without_any_placement_is_dropped_with_a_warning() {
        let original = base_package(
            "<w:document xmlns:w=\"http://schemas.openxmlformats.org/wordprocessingml/2006/main\"><w:body><w:p><w:r><w:t>old</w:t></w:r></w:p></w:body></w:document>",
        );
        let request: S13SaveRequest = serde_json::from_value(json!({
            "determinism": determinism(),
            "document": { "content": [
                text_paragraph("new", None),
                {
                    "type": "paragraph",
                    "content": [{
                        "type": "run",
                        "content": [{
                            "type": "chart",
                            "chart": {
                                "type": "chart", "chartType": "column",
                                "rId": "rIdChart1", "path": "word/charts/chart1.xml",
                                "series": [], "plotGroups": []
                            }
                        }]
                    }]
                }
            ] },
            "options": { "updateModifiedDate": false }
        }))
        .expect("request");
        let (saved, warnings) = write_docx_s13_with_warnings(request, &original).expect("save");
        assert_eq!(
            warnings,
            [
                "chart run carries no drawing to replay (rId rIdChart1); keeping the run out of the output"
            ]
        );
        let document = String::from_utf8(part_map(&saved)["word/document.xml"].clone()).unwrap();
        assert!(document.contains("<w:t>new</w:t>"));
        assert!(!document.contains("c:chart"));
    }

    #[test]
    fn chart_placements_resolve_under_declared_namespace_prefixes() {
        let drawing = "<x:drawing><wp:inline><a:graphic><a:graphicData><ch:chart r:id=\"rId5\"/></a:graphicData></a:graphic></wp:inline></x:drawing>";
        let xml = format!(
            "<x:document xmlns:x=\"http://schemas.openxmlformats.org/wordprocessingml/2006/main\" xmlns:ch=\"http://schemas.openxmlformats.org/drawingml/2006/chart\"><x:body><x:p><x:r>{drawing}</x:r></x:p></x:body></x:document>"
        );
        assert_eq!(
            chart_drawings_in_part(&xml).get("rId5").map(String::as_str),
            Some(drawing)
        );
        let strict_drawing = "<s:drawing><wp:inline><a:graphic><a:graphicData><t:chart r:id=\"rId5\"/></a:graphicData></a:graphic></wp:inline></s:drawing>";
        let strict = format!(
            "<?xml version=\"1.0\"?><s:document xmlns:s=\"http://purl.oclc.org/ooxml/wordprocessingml/main\" xmlns:t=\"http://purl.oclc.org/ooxml/drawingml/chart\"><s:body><s:p><s:r>{strict_drawing}</s:r></s:p></s:body></s:document>"
        );
        assert_eq!(
            chart_drawings_in_part(&strict)
                .get("rId5")
                .map(String::as_str),
            Some(strict_drawing)
        );
        let legacy = "<w:document><w:body><w:p><w:r><w:drawing><c:chart r:id=\"rId5\"/></w:drawing></w:r></w:p></w:body></w:document>";
        assert_eq!(
            chart_drawings_in_part(legacy)
                .get("rId5")
                .map(String::as_str),
            Some("<w:drawing><c:chart r:id=\"rId5\"/></w:drawing>")
        );
    }

    #[test]
    fn a_chart_inside_another_drawing_resolves_to_its_own_placement() {
        let inner = "<w:drawing><c:chart r:id=\"rId5\"/></w:drawing>";
        let xml = format!(
            "<w:document><w:body><w:p><w:r><w:drawing><wps:txbx>{inner}</wps:txbx></w:drawing></w:r></w:p></w:body></w:document>"
        );
        assert_eq!(
            chart_drawings_in_part(&xml).get("rId5").map(String::as_str),
            Some(inner)
        );
    }

    #[test]
    fn unclosed_drawings_do_not_multiply_the_text_kept_for_charts() {
        let open: String = (0..2_000)
            .map(|id| format!("<w:drawing><c:chart r:id=\"rId{id}\"/>"))
            .collect();
        let drawings = chart_drawings_in_part(&format!("<w:document>{open}</w:drawing>"));
        assert_eq!(
            drawings,
            HashMap::from([(
                "rId1999".to_owned(),
                "<w:drawing><c:chart r:id=\"rId1999\"/></w:drawing>".to_owned()
            )])
        );
    }

    #[test]
    fn a_comment_neither_ends_nor_holds_a_chart_placement() {
        let drawing =
            "<w:drawing><c:chart r:id='rId5'/><!-- <w:drawing/> </w:drawing> --></w:drawing >";
        let xml = format!(
            "<w:document><!-- <w:drawing><c:chart r:id=\"rId6\"/></w:drawing> -->{drawing}</w:document>"
        );
        assert_eq!(
            chart_drawings_in_part(&xml),
            HashMap::from([("rId5".to_owned(), drawing.to_owned())])
        );
    }

    #[test]
    fn removed_new_header_footer_relationships_are_not_registered() {
        let original = base_package(
            "<w:document xmlns:w=\"http://schemas.openxmlformats.org/wordprocessingml/2006/main\"><w:body/></w:document>",
        );
        let request: S13SaveRequest = serde_json::from_value(json!({
            "determinism": determinism(),
            "document": { "content": [text_paragraph("Body text", None)] },
            "relationshipEntries": [
                ["rId_new_header_default", {
                    "id": "rId_new_header_default",
                    "type": relationship_types::HEADER,
                    "target": "header1.xml"
                }],
                ["rId_new_footer_default", {
                    "id": "rId_new_footer_default",
                    "type": relationship_types::FOOTER,
                    "target": "footer1.xml"
                }]
            ],
            "options": { "updateModifiedDate": false }
        }))
        .expect("request");
        let before = part_map(&original);
        let after = part_map(&write_docx_s13(request, &original).expect("save"));

        for path in ["[Content_Types].xml", "word/_rels/document.xml.rels"] {
            assert_eq!(after[path], before[path], "{path}");
        }
        for path in ["word/header1.xml", "word/footer1.xml"] {
            assert!(!after.contains_key(path), "{path}");
        }
    }

    #[test]
    fn removed_source_header_footer_relationships_and_parts_are_preserved() {
        let original = base_package(
            "<w:document xmlns:w=\"http://schemas.openxmlformats.org/wordprocessingml/2006/main\"><w:body/></w:document>",
        );
        let mut parts = part_map(&original);
        let rels_path = "word/_rels/document.xml.rels";
        let mut rels = String::from_utf8(parts[rels_path].clone()).expect("relationships");
        let mut types = String::from_utf8(parts["[Content_Types].xml"].clone()).expect("types");
        let mut relationships = Vec::new();
        for (kind, rel_type, content_type, xml) in [
            (
                "header",
                relationship_types::HEADER,
                HEADER_CONTENT_TYPE,
                "<w:hdr/>",
            ),
            (
                "footer",
                relationship_types::FOOTER,
                FOOTER_CONTENT_TYPE,
                "<w:ftr/>",
            ),
        ] {
            let id = format!("rId_{kind}");
            let target = format!("{kind}1.xml");
            let path = format!("word/{target}");
            rels = rels.replace(
                "</Relationships>",
                &format!("<Relationship Id=\"{id}\" Type=\"{rel_type}\" Target=\"{target}\"/></Relationships>"),
            );
            types = types.replace(
                "</Types>",
                &format!("<Override PartName=\"/{path}\" ContentType=\"{content_type}\"/></Types>"),
            );
            parts.insert(path, xml.as_bytes().to_vec());
            relationships.push(json!([id, { "id": id, "type": rel_type, "target": target }]));
            let new_id = format!("rId_new_{kind}_default");
            relationships.push(json!([new_id, {
                "id": new_id, "type": rel_type, "target": format!("{kind}2.xml")
            }]));
        }
        parts[rels_path] = rels.into_bytes();
        parts["[Content_Types].xml"] = types.into_bytes();
        let original_parts: Vec<_> = parts
            .iter()
            .map(|(path, bytes)| (path.clone(), bytes.clone()))
            .collect();
        let request: S13SaveRequest = serde_json::from_value(json!({
            "determinism": determinism(),
            "document": { "content": [text_paragraph("Body text", None)] },
            "relationshipEntries": relationships,
            "options": { "updateModifiedDate": false }
        }))
        .expect("request");
        let saved = part_map(&write_docx_s13_parts(request, &original_parts, None).expect("save"));

        for path in [
            "[Content_Types].xml",
            rels_path,
            "word/header1.xml",
            "word/footer1.xml",
        ] {
            assert_eq!(saved[path], parts[path], "{path}");
        }
    }

    #[test]
    fn package_ids_and_media_names_are_scoped_across_body_and_headers() {
        let original = base_package(
            "<w:document xmlns:w=\"http://schemas.openxmlformats.org/wordprocessingml/2006/main\"><w:body/></w:document>",
        );
        let request: S13SaveRequest = serde_json::from_value(json!({
            "determinism": determinism(),
            "document": {
                "content": [image_paragraph("data:image/png;base64,AQID")]
            },
            "headerEntries": [["rIdHeader", {
                "type": "header",
                "hdrFtrType": "default",
                "content": [image_paragraph("data:image/png;base64,BAUG")]
            }]],
            "relationshipEntries": [["rIdHeader", {
                "id": "rIdHeader",
                "type": relationship_types::HEADER,
                "target": "header1.xml"
            }]],
            "options": { "updateModifiedDate": false }
        }))
        .expect("request");
        let saved = write_docx_s13(request, &original).expect("save");
        let parts = part_map(&saved);

        assert_eq!(parts["word/media/image1.png"], [1, 2, 3]);
        assert_eq!(parts["word/media/image2.png"], [4, 5, 6]);
        let document = String::from_utf8_lossy(&parts["word/document.xml"]);
        let header = String::from_utf8_lossy(&parts["word/header1.xml"]);
        let document_id = XmlTagIter::new(&document, "wp:docPr")
            .next()
            .and_then(|tag| xml_attribute(tag, "id"))
            .unwrap();
        let header_id = XmlTagIter::new(&header, "wp:docPr")
            .next()
            .and_then(|tag| xml_attribute(tag, "id"))
            .unwrap();
        assert_ne!(document_id, header_id);
        assert!(
            String::from_utf8_lossy(&parts["[Content_Types].xml"])
                .contains("PartName=\"/word/header1.xml\"")
        );
        assert!(
            String::from_utf8_lossy(&parts["word/_rels/document.xml.rels"])
                .contains("Id=\"rIdHeader\"")
        );
    }

    #[test]
    fn a_new_picture_reuses_a_content_type_whose_extension_is_in_capitals() {
        for declared in ["png", "PNG", "Png"] {
            let mut parts = part_map(&base_package(
                "<w:document xmlns:w=\"http://schemas.openxmlformats.org/wordprocessingml/2006/main\"><w:body/></w:document>",
            ));
            let types = String::from_utf8(parts["[Content_Types].xml"].clone()).unwrap();
            let types = types.replacen(
                "<Default ",
                &format!("<Default Extension=\"{declared}\" ContentType=\"image/png\"/><Default "),
                1,
            );
            parts.insert("[Content_Types].xml".to_owned(), types.clone().into_bytes());
            let original = ooxml_opc::rezip_parts(&parts.into_iter().collect::<Vec<_>>()).unwrap();
            let request: S13SaveRequest = serde_json::from_value(json!({
                "determinism": determinism(),
                "document": { "content": [image_paragraph("data:image/png;base64,AQID")] },
                "options": { "updateModifiedDate": false }
            }))
            .expect("request");
            let saved = part_map(&write_docx_s13(request, &original).expect("save"));

            assert_eq!(saved["word/media/image1.png"], [1, 2, 3]);
            assert_eq!(
                String::from_utf8_lossy(&saved["[Content_Types].xml"]),
                types,
                "{declared}"
            );
        }
    }

    fn saved_pictures(content: Vec<&str>) -> (IndexMap<String, Vec<u8>>, S13SaveReport) {
        let original = base_package(
            "<w:document xmlns:w=\"http://schemas.openxmlformats.org/wordprocessingml/2006/main\"><w:body/></w:document>",
        );
        let mut content: Vec<_> = content.into_iter().map(image_paragraph).collect();
        content.push(text_paragraph("Two hours of work", None));
        let request: S13SaveRequest = serde_json::from_value(json!({
            "determinism": determinism(),
            "document": { "content": content },
            "options": { "updateModifiedDate": false }
        }))
        .expect("request");
        let original: Vec<_> = part_map(&original).into_iter().collect();
        let (bytes, report) =
            write_docx_s13_parts_with_report(request, &original, None).expect("save");
        (part_map(&bytes), report)
    }

    #[test]
    fn a_picture_is_saved_however_its_address_is_written() {
        for url in crate::data_url::tests::FORMS {
            let (parts, report) = saved_pictures(vec![url]);
            assert_eq!(parts["word/media/image1.png"], [251, 255, 191, 1], "{url}");
            assert!(report.structure_dropped.is_empty(), "{url}");
            let document = String::from_utf8_lossy(&parts["word/document.xml"]);
            let links = String::from_utf8_lossy(&parts["word/_rels/document.xml.rels"]);
            let link = XmlTagIter::new(&document, "a:blip").next().unwrap();
            let id = xml_attribute(link, "r:embed").unwrap();
            assert!(links.contains(&format!("Id=\"{id}\"")), "{url}");
        }
    }

    /// What each picture of a part points at, by the relationships of the part.
    fn picture_targets(parts: &IndexMap<String, Vec<u8>>, name: &str) -> Vec<String> {
        let xml = String::from_utf8_lossy(&parts[&format!("word/{name}.xml")]);
        let links = String::from_utf8_lossy(&parts[&format!("word/_rels/{name}.xml.rels")]);
        XmlTagIter::new(&xml, "a:blip")
            .map(|blip| {
                let id = xml_attribute(blip, "r:embed").expect("a picture has a file");
                relationship_tags(&links)
                    .find(|tag| xml_attribute(tag, "Id") == Some(id))
                    .and_then(|tag| xml_attribute(tag, "Target"))
                    .unwrap_or("nothing")
                    .to_owned()
            })
            .collect()
    }

    #[test]
    fn pictures_in_content_controls_are_saved_wherever_the_control_stands() {
        let [one, two] = ["AQID", "BAUG"].map(|bytes| format!("data:image/png;base64,{bytes}"));
        let control = |content: serde_json::Value| json!({ "type": "blockSdt", "properties": { "sdtType": "richText", "id": 7 }, "content": content });
        let table = |content: serde_json::Value| json!({ "type": "table", "rows": [{ "type": "tableRow", "cells": [{ "type": "tableCell", "content": content }] }] });
        let inside = || control(json!([image_paragraph(&one), image_paragraph(&two)]));
        let mut parts = part_map(&base_package(
            "<w:document xmlns:w=\"http://schemas.openxmlformats.org/wordprocessingml/2006/main\"><w:body/></w:document>",
        ));
        parts.insert(
            "word/styles.xml".to_owned(),
            b"<w:styles xmlns:w=\"http://schemas.openxmlformats.org/wordprocessingml/2006/main\"/>"
                .to_vec(),
        );
        parts.insert(
            "word/_rels/document.xml.rels".to_owned(),
            format!("<Relationships xmlns=\"http://schemas.openxmlformats.org/package/2006/relationships\"><Relationship Id=\"rId1\" Type=\"{}\" Target=\"styles.xml\"/></Relationships>", "http://schemas.openxmlformats.org/officeDocument/2006/relationships/styles").into_bytes(),
        );
        let original: Vec<_> = parts.into_iter().collect();
        for (place, blocks) in [
            ("the body", json!([inside()])),
            ("a cell", json!([table(json!([inside()]))])),
            ("a control", json!([control(json!([inside()]))])),
            (
                "a table in a control",
                json!([control(json!([table(json!([
                    image_paragraph(&one),
                    image_paragraph(&two)
                ]))]))]),
            ),
            (
                "one in and one beside",
                json!([
                    control(json!([image_paragraph(&one)])),
                    image_paragraph(&two)
                ]),
            ),
        ] {
            let request: S13SaveRequest = serde_json::from_value(json!({
                "determinism": determinism(),
                "document": { "content": blocks },
                "options": { "updateModifiedDate": false }
            }))
            .expect("request");
            let (bytes, report) =
                write_docx_s13_parts_with_report(request, &original, None).expect("save");
            let parts = part_map(&bytes);
            let targets = picture_targets(&parts, "document");
            assert_eq!(targets, ["media/image1.png", "media/image2.png"], "{place}");
            assert_eq!(parts["word/media/image1.png"], [1, 2, 3], "{place}");
            assert_eq!(parts["word/media/image2.png"], [4, 5, 6], "{place}");
            assert!(report.structure_dropped.is_empty(), "{place}");
        }
    }

    #[test]
    fn a_picture_without_bytes_is_left_out_and_named_and_the_rest_is_saved() {
        let elsewhere = ["https://example.com/a.png", "blob:https://example.com/1"];
        for url in crate::data_url::tests::UNREADABLE
            .into_iter()
            .chain(elsewhere)
        {
            let (parts, report) = saved_pictures(vec![url, "data:image/png;base64,AQID"]);
            let document = String::from_utf8_lossy(&parts["word/document.xml"]);
            assert!(document.contains("Two hours of work"), "{url}");
            assert_eq!(document.matches("<w:drawing").count(), 1, "{url}");
            assert_eq!(parts["word/media/image1.png"], [1, 2, 3], "{url}");
            let dropped = &report.structure_dropped;
            assert_eq!(dropped.len(), 1, "{url}");
            assert_eq!(dropped[0].part, "word/document.xml");
            assert_eq!(dropped[0].dropped, ["w:drawing"]);
        }
    }

    #[test]
    fn multiple_new_relationships_in_one_save_get_unique_ids() {
        let original = base_package(
            "<w:document xmlns:w=\"http://schemas.openxmlformats.org/wordprocessingml/2006/main\"><w:body/></w:document>",
        );
        let request: S13SaveRequest = serde_json::from_value(json!({
            "determinism": determinism(),
            "document": { "content": [{
                "type": "paragraph",
                "content": [
                    {
                        "type": "hyperlink",
                        "href": "https://a.example",
                        "children": [{
                            "type": "run",
                            "content": [{ "type": "text", "text": "first" }]
                        }]
                    },
                    {
                        "type": "hyperlink",
                        "href": "https://b.example",
                        "children": [{
                            "type": "run",
                            "content": [{ "type": "text", "text": "second" }]
                        }]
                    }
                ]
            }, image_paragraph("data:image/png;base64,AQID"), image_paragraph("data:image/png;base64,BAUG")] },
            "options": { "updateModifiedDate": false }
        }))
        .expect("request");
        let saved = write_docx_s13(request, &original).expect("save");
        let parts = part_map(&saved);
        let document = String::from_utf8_lossy(&parts["word/document.xml"]);
        let relationships = String::from_utf8_lossy(&parts["word/_rels/document.xml.rels"]);

        let hyperlink_ids: Vec<String> = XmlTagIter::new(&document, "w:hyperlink")
            .filter_map(|tag| xml_attribute(tag, "r:id").map(str::to_owned))
            .collect();
        assert_eq!(hyperlink_ids.len(), 2);
        assert_ne!(hyperlink_ids[0], hyperlink_ids[1]);
        let media_ids: Vec<String> = XmlTagIter::new(&document, "a:blip")
            .filter_map(|tag| xml_attribute(tag, "r:embed").map(str::to_owned))
            .collect();
        assert_eq!(media_ids.len(), 2);
        assert_ne!(media_ids[0], media_ids[1]);

        let declared: Vec<&str> = relationship_tags(&relationships)
            .filter_map(|tag| xml_attribute(tag, "Id"))
            .collect();
        for relationship_id in hyperlink_ids.iter().chain(&media_ids) {
            assert!(
                declared.iter().any(|id| id == relationship_id),
                "missing relationship {relationship_id}"
            );
        }
        let mut unique = declared.clone();
        unique.sort_unstable();
        unique.dedup();
        assert_eq!(declared.len(), unique.len());
        assert!(relationships.contains("Target=\"https://a.example\""));
        assert!(relationships.contains("Target=\"https://b.example\""));
        assert_eq!(parts["word/media/image1.png"], [1, 2, 3]);
        assert_eq!(parts["word/media/image2.png"], [4, 5, 6]);
    }

    #[test]
    fn shared_header_rels_dedupe_watermark_media_relationship() {
        let original = base_package(
            "<w:document xmlns:w=\"http://schemas.openxmlformats.org/wordprocessingml/2006/main\"><w:body/></w:document>",
        );
        let watermark = json!({
            "kind": "picture",
            "dataUrl": "data:image/png;base64,AQID",
            "scale": 1.0,
            "washout": true
        });
        let header_entry = |rel: &str, kind: &str| {
            json!([rel, {
                "type": "header",
                "hdrFtrType": kind,
                "content": [],
                "watermark": watermark.clone()
            }])
        };
        let request: S13SaveRequest = serde_json::from_value(json!({
            "determinism": determinism(),
            "document": { "content": [text_paragraph("x", None)] },
            "headerEntries": [
                header_entry("rIdHeaderA", "default"),
                header_entry("rIdHeaderB", "first"),
            ],
            "relationshipEntries": [
                ["rIdHeaderA", {
                    "id": "rIdHeaderA",
                    "type": relationship_types::HEADER,
                    "target": "header1.xml"
                }],
                ["rIdHeaderB", {
                    "id": "rIdHeaderB",
                    "type": relationship_types::HEADER,
                    "target": "header1.xml"
                }],
            ],
            "options": { "updateModifiedDate": false }
        }))
        .expect("request");
        let saved = write_docx_s13(request, &original).expect("save");
        let parts = part_map(&saved);

        let rels = String::from_utf8_lossy(&parts["word/_rels/header1.xml.rels"]);
        let media_rels: Vec<&str> = relationship_tags(&rels)
            .filter(|tag| xml_attribute(tag, "Target") == Some("media/image1.png"))
            .collect();
        assert_eq!(media_rels.len(), 1, "{rels}");
        assert_eq!(parts["word/media/image1.png"], [1, 2, 3]);
    }

    /// A field whose result spans paragraphs, holding `inline` as its structured result and
    /// `field_result` as the runs a save writes.
    fn spanning_field(inline: serde_json::Value, field_result: serde_json::Value) -> InlineNode {
        serde_json::from_value(json!({
            "type": "complexField",
            "instruction": "QUOTE x",
            "fieldType": "QUOTE",
            "fieldCode": [],
            "fieldResult": field_result,
            "structuredResult": { "inline": inline, "blockCount": 1 }
        }))
        .unwrap()
    }

    fn drawing_run(relationship_id: &str) -> serde_json::Value {
        json!({
            "type": "run",
            "content": [{
                "type": "drawing",
                "image": {
                    "type": "image",
                    "rId": relationship_id,
                    "src": "data:image/png;base64,AQID",
                    "size": { "width": 9525, "height": 9525 },
                    "wrap": { "type": "inline" }
                }
            }]
        })
    }

    fn hyperlink_value() -> serde_json::Value {
        json!({ "type": "hyperlink", "anchor": "top", "children": [] })
    }

    #[test]
    fn selective_save_counts_paragraphs_in_a_linked_simple_field() {
        let drawing = json!({"type": "run", "content": [{
            "type": "opaqueDrawing", "kind": "pict",
            "xml": "<w:pict><v:shape><v:textbox><w:txbxContent><w:p/></w:txbxContent></v:textbox></v:shape></w:pict>"
        }]});
        let mut link = hyperlink_value();
        link["structuredChildren"] = json!([{
            "type": "simpleField", "instruction": " QUOTE x ", "fieldType": "QUOTE",
            "content": [drawing]
        }]);
        let paragraph: Arc<Paragraph> =
            serde_json::from_value(json!({"type": "paragraph", "content": [link]})).unwrap();
        let mut index = SelectiveParagraphIndex::new(&[]);
        index.paragraph(&paragraph).unwrap();
        let settings = serde_json::from_value(determinism()).unwrap();
        let mut context = SerializerContext::new(&settings).unwrap();
        let saved = serialize_paragraph(&paragraph, &mut context).unwrap();
        assert_eq!(index.count, 2);
        assert_eq!(count_paragraph_elements(&saved), Some(index.count));
    }

    #[test]
    fn a_field_spanning_paragraphs_finds_drawings_in_its_written_runs_only() {
        let written = spanning_field(json!([]), json!([drawing_run("rIdResult")]));
        assert!(inline_has_drawing_image(&written, true, true));
        let copied = spanning_field(json!([drawing_run("rIdInline")]), json!([]));
        assert!(!inline_has_drawing_image(&copied, true, true));
    }

    #[test]
    fn a_field_spanning_paragraphs_visits_the_images_of_its_written_runs() {
        let mut node = spanning_field(
            json!([drawing_run("rIdInline")]),
            json!([drawing_run("rIdResult")]),
        );
        let mut visited = Vec::new();
        visit_inline_images(
            &mut node,
            &mut |image| {
                visited.push(image.relationship_id.clone());
                true
            },
            true,
            true,
        );
        assert_eq!(visited, ["rIdResult"]);
    }

    #[test]
    fn a_field_spanning_paragraphs_holds_no_hyperlink_of_its_inline_copy() {
        let node = spanning_field(json!([hyperlink_value()]), json!([]));
        assert!(!inline_has_hyperlink(&node, true, true));
    }

    #[test]
    fn a_field_spanning_paragraphs_visits_no_hyperlink_of_its_inline_copy() {
        let mut node = spanning_field(json!([hyperlink_value()]), json!([]));
        let mut visited = 0;
        visit_inline_hyperlinks(&mut node, &mut |_| visited += 1, true, true);
        assert_eq!(visited, 0);
    }

    #[test]
    fn a_field_spanning_paragraphs_allocates_drawing_ids_for_its_written_runs_only() {
        let allocates = |node: &InlineNode| {
            let mut index = SelectiveParagraphIndex::new(&[]);
            index.inline(node).unwrap();
            index.allocates_ids
        };
        let written = spanning_field(json!([]), json!([drawing_run("")]));
        assert!(allocates(&written));
        let copied = spanning_field(json!([drawing_run("")]), json!([]));
        assert!(!allocates(&copied));
    }

    #[test]
    fn relationship_id_scan_advances_past_digits_or_one_character() {
        assert_eq!(find_max_relationship_id(r#"Id="rIdId="rId7""#), (0, false));
        assert_eq!(find_max_relationship_id(r#"Id="rId3Id="rId7""#), (7, false));
        assert_eq!(find_max_relationship_id(r#"Id="rIdéId="rId7""#), (7, true));
        assert_eq!(find_max_relationship_id(r#"Id="rId"#), (0, false));
    }

    #[test]
    fn quoted_ids_are_read_in_both_quotes() {
        let xml = r#"<a r:id="rId7"/><a r:id='rId3'/><a r:id="rId"/><a r:id="rIdOld9"/>
            <a r:id="rId99999999999999999999"/><t>rId12</t><a r:id="rId5x"/>"#;
        let numbers: Vec<_> = quoted_id_numbers(xml.as_bytes()).collect();
        assert_eq!(numbers, [7, 3, 5]);
    }

    fn relationship_index(xml: &str) -> RelationshipsIndex {
        RelationshipsIndex::parse(xml.as_bytes(), true, || Some(xml.as_bytes())).unwrap()
    }

    #[test]
    fn relationship_ids_wrap_to_zero_after_existing_maximum() {
        let xml = r#"<Relationships><Relationship Id="rId18446744073709551615"/></Relationships>"#;
        let index = relationship_index(xml);
        assert_eq!(index.next_id(), "rId0");
    }

    #[test]
    fn relationship_ids_repeat_the_maximum_after_pushing_it() {
        let xml = r#"<Relationships><Relationship Id="rId18446744073709551614"/></Relationships>"#;
        let mut index = relationship_index(xml);
        let id = index.next_id();
        assert_eq!(id, "rId18446744073709551615");
        index.push_new(id, "type", "a.xml".to_owned(), None);
        assert_eq!(index.next_id(), "rId18446744073709551615");
    }

    #[test]
    fn relationship_ids_survive_unicode_and_overflow_suffixes() {
        const SUFFIXES: [&str; 13] = [
            "",
            "é",
            "😀",
            "1é",
            "x",
            "0",
            "1",
            "2",
            "7",
            "007",
            "18446744073709551614",
            "18446744073709551615",
            "99999999999999999999999",
        ];
        for first in SUFFIXES {
            for second in SUFFIXES {
                let elements: Vec<String> = [first, second]
                    .iter()
                    .enumerate()
                    .map(|(index, suffix)| {
                        format!(
                            "<Relationship Id=\"rId{suffix}\" Type=\"{}\" Target=\"target{index}.xml\"/>",
                            relationship_types::HYPERLINK
                        )
                    })
                    .collect();
                let xml = format!(
                    "<Relationships xmlns=\"http://schemas.openxmlformats.org/package/2006/relationships\">{}</Relationships>",
                    elements.concat()
                );
                let mut index = relationship_index(&xml);
                let existing: HashSet<String> = [first, second]
                    .iter()
                    .map(|suffix| format!("rId{suffix}"))
                    .collect();
                let mut added = Vec::new();
                for number in 0..3 {
                    let id = index.next_id();
                    index.push_new(
                        id.clone(),
                        relationship_types::HYPERLINK,
                        format!("new{number}.xml"),
                        None,
                    );
                    added.push(id);
                }
                let wraps = [first, second]
                    .iter()
                    .any(|suffix| suffix.parse::<u64>().is_ok_and(|n| n >= u64::MAX - 1));
                if !wraps {
                    for id in &added {
                        assert!(!existing.contains(id), "rId{first}, rId{second}: {id}");
                    }
                    let unique: HashSet<&String> = added.iter().collect();
                    assert_eq!(unique.len(), added.len(), "rId{first}, rId{second}");
                }
                let serialized = index
                    .serialize()
                    .unwrap_or_else(|| panic!("rId{first}, rId{second}"));
                for element in &elements {
                    assert!(serialized.contains(element), "rId{first}, rId{second}");
                }
                for id in &added {
                    assert!(serialized.contains(&format!("Id=\"{id}\"")));
                }
            }
        }
    }

    #[test]
    fn relationship_ids_survive_quoted_and_character_reference_ids() {
        let elements = [
            "<Relationship Id='rIdé' Type=\"type\" Target=\"a.xml\"/>",
            "<Relationship Id='rId7' Type=\"type\" Target=\"b.xml\"/>",
            "<Relationship Id=\"rId&#55;\" Type=\"type\" Target=\"c.xml\"/>",
            "<Relationship Id=\"rId&#233;\" Type=\"type\" Target=\"d.xml\"/>",
            "<Relationship Id='rId&#x1F600;' Type=\"type\" Target=\"e.xml\"/>",
            "<Relationship Id=\"rId12\" Type=\"type\" Target=\"f.xml\"/>",
        ];
        let xml = format!(
            "<Relationships xmlns=\"http://schemas.openxmlformats.org/package/2006/relationships\">{}</Relationships>",
            elements.concat()
        );
        let mut index = relationship_index(&xml);
        let mut added = Vec::new();
        for number in 0..3 {
            let id = index.next_id();
            index.push_new(id.clone(), "type", format!("new{number}.xml"), None);
            added.push(id);
        }
        assert_eq!(added.first().map(String::as_str), Some("rId13"));
        let unique: HashSet<&String> = added.iter().collect();
        assert_eq!(unique.len(), added.len());
        let serialized = index.serialize().expect("serialized relationships");
        for element in elements {
            assert!(serialized.contains(element), "{serialized}");
        }
        for id in &added {
            assert!(serialized.contains(&format!("Id=\"{id}\"")), "{serialized}");
        }
    }

    #[test]
    fn a_number_that_a_part_still_names_is_not_given_to_a_new_relationship() {
        let parts = [
            (
                "word/document.xml",
                r#"<a:blip r:embed="rId1"/><a:blip r:embed='rId3'/>"#,
            ),
            ("word/comments.xml", "<w:comments/>"),
            ("word/header1.xml", r#"<a:blip r:embed="rId1"/>"#),
        ]
        .map(|(path, xml)| (path.to_owned(), xml.as_bytes().to_vec()));
        let mut package = Package::new(&parts, "word/document.xml".to_owned());
        let styles = relationship_types::STYLES;
        relate_part("word/styles.xml", styles, "type", None, &mut package);
        ensure_comment_parts(&mut package).unwrap();
        let links = package.text("word/_rels/document.xml.rels").unwrap();
        let ids: Vec<_> = relationship_tags(&links)
            .filter_map(|tag| xml_attribute(tag, "Id"))
            .collect();
        assert_eq!(ids, ["rId4", "rId5"]);
        let header = "word/_rels/header1.xml.rels";
        let mut links = read_rels_or_stub(&package, header).unwrap();
        assert_eq!(links.free_id(&package, header), "rId2");
    }

    #[test]
    fn relationship_ids_after_ordinary_ids_are_next_numbers() {
        let xml = "<Relationships xmlns=\"http://schemas.openxmlformats.org/package/2006/relationships\"><Relationship Id=\"rId1\" Type=\"type\" Target=\"a.xml\"/><Relationship Id=\"rId3\" Type=\"type\" Target=\"b.xml\"/><Relationship Id=\"rId12\" Type=\"type\" Target=\"c.xml\"/></Relationships>";
        let mut index = relationship_index(xml);
        let mut added = Vec::new();
        for number in 0..3 {
            let id = index.next_id();
            index.push_new(id.clone(), "type", format!("new{number}.xml"), None);
            added.push(id);
        }
        assert_eq!(added, ["rId13", "rId14", "rId15"]);
    }
}
