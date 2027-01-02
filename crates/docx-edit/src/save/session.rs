use std::borrow::Cow;
use std::cmp::Ordering::{Equal, Greater, Less};
use std::collections::{BTreeMap, BTreeSet, HashSet};
use std::fmt;
use std::ops::Range;
use std::sync::Arc;

use crate::reading_order::{StoryPlace as _, StoryText as _};
use docx_parse::content_control::{checkbox_glyph, checkbox_showing, is_checkbox};
use docx_parse::document::{DocumentBody, Section, get_paragraph_text};
use docx_parse::inline::{InlineNode, InlineSdt, Run, RunContent, RunType};
use docx_parse::paragraph::{Paragraph, ParagraphContent};
use docx_parse::paragraph_identity::{
    ParagraphOccurrence, UnusualSpots, paragraph_occurrences, patch_paragraph_ids,
};
use docx_parse::paragraph_patch::{
    Attrs, InsertedTextV1, ParagraphPatchV1, PatchErrorCode, UnitV1,
};
use docx_parse::s9::{S9DocumentBodyWire, S9PackageWire, S9SectionWire};
use docx_parse::serializer::paragraph_ids::{S13TouchedPart, S13WholePart};
use docx_parse::serializer::s13::{self, update_core_properties};
use docx_parse::serializer::{
    DroppedStructure, KeptParagraph, S13PageNumbers, S13ParagraphId, S13ParagraphIds,
    S13PatchedPart, S13SaveOptions, S13SaveReport, S13SaveRequest, S13SelectiveSave,
    S13SourceParagraphs, S13SpliceAnchor, S13SplicedPart, SerializerDeterminism,
    with_text_controls_joined, write_docx_s13_parts_with_complete_changes,
    write_docx_s13_parts_with_report,
};
use docx_parse::xml::{ParseBudget, ParseLimits, XmlDocument, XmlElement, XmlNode, parse_xml};
use docx_parse::{BlockContent, S9DocumentWire, story_block_elements};
use ooxml_opc::RetainedPackage;
use serde::{Deserialize, Serialize};
use yrs::types::text::YChange;
use yrs::{Any, Map, Out, ReadTxn, Transact};

use super::parse_source_part;
use super::revision_ids::{RevisionIdsError, SaveRevisionIds, assign_projected_revision_ids};
use super::sections::json_equal;
use crate::compare::{Namespaces, is_revision, word_ids};
use crate::identity::{
    ParagraphIdOrigin, ParagraphIdentities, ParagraphOrigin, ParagraphRef, ParagraphSavePlan,
    SourceIndex, SpliceAnchor, SplicedPart, TAKEN_OVER,
};
use crate::ops::utf16_len;
use crate::projection::{
    MOVED, ProjectionError, ProjectionFamily, ProjectionInput, ProjectionOutput,
    ProjectionRevisionIds, runs, unsourced,
};
use crate::{EditingDoc, SegmentContent, StorySegment};

const DEFAULT_NOW: &str = "1970-01-01T00:00:00.000Z";
const BODY_STORY: &str = "body";
const CORE_PROPERTIES_PART: &str = "docProps/core.xml";
const CORE_PROPERTIES_NS: &str =
    "http://schemas.openxmlformats.org/package/2006/metadata/core-properties";
const DCTERMS_NS: &str = "http://purl.org/dc/terms/";
const XSI_NS: &str = "http://www.w3.org/2001/XMLSchema-instance";
const STORY_DEFERRALS_KEPT: [&str; 3] = ["sectionRanges", "rawBlock", "bookmarks"];
const RETAINED_SOURCE_KINDS: [&str; 4] = ["field", "tab", "break", "noteRef"];
/// Blocks the projection keeps as source bytes, which a paragraph write leaves alone.
const SOURCE_CONTAINER_KINDS: [&str; 3] = ["table", "blockSdt", "rawBlock"];

/// How [`EditingDoc::save_docx_with_options`] stamps the package.
#[derive(Clone, Debug, PartialEq, Eq)]
pub struct SessionSaveOptions {
    /// The UTC ISO-8601 millisecond time the save writes as now.
    pub now: String,
    pub update_modified_date: bool,
    pub modified_by: Option<String>,
    /// The serializer seed; `None` uses the SHA-256 of the source package.
    pub seed: Option<String>,
    /// Word ids for session revisions, by session revision id; others are numbered at save.
    pub revision_ids: BTreeMap<String, RevisionNumbers>,
    /// Writes only these main-document paragraphs, by source location, instead of the
    /// session's paragraph plan.
    pub source_paragraphs: Option<S13SourceParagraphs>,
}

impl Default for SessionSaveOptions {
    fn default() -> Self {
        Self {
            now: DEFAULT_NOW.to_owned(),
            update_modified_date: false,
            modified_by: None,
            seed: None,
            revision_ids: BTreeMap::new(),
            source_paragraphs: None,
        }
    }
}

/// The Word ids of one session revision's deletion and insertion.
#[derive(Clone, Copy, Debug, Default, Deserialize, Eq, PartialEq, Serialize)]
#[serde(rename_all = "camelCase")]
pub struct RevisionNumbers {
    #[serde(skip_serializing_if = "Option::is_none")]
    pub insertion: Option<u32>,
    #[serde(skip_serializing_if = "Option::is_none")]
    pub deletion: Option<u32>,
}

/// The package a session save wrote and what it changed, kept or dropped.
#[derive(Clone, Debug)]
pub struct SessionSave {
    pub bytes: Vec<u8>,
    pub report: SessionSaveReport,
}

/// What a session save changed, kept as source bytes or dropped.
#[derive(Clone, Debug, Default)]
pub struct SessionSaveReport {
    /// Parts whose bytes differ from the source, added or removed, sorted by path.
    pub changed_parts: Vec<String>,
    /// Paragraphs kept as their source bytes although they changed, counted per part.
    pub kept_unchanged: BTreeMap<String, u32>,
    pub kept_paragraphs: Vec<KeptParagraph>,
    /// Structure the save dropped from story parts it wrote whole; empty when none.
    pub structure_dropped: Vec<DroppedStructure>,
}

/// Why a session cannot be saved natively.
#[derive(Debug)]
#[non_exhaustive]
pub enum SessionSaveError {
    /// The session was not opened from DOCX bytes.
    NoSource,
    /// The session holds an edit the native save does not write yet.
    Unsupported(Unsupported),
    Projection(ProjectionError),
    RevisionIds(RevisionIdsError),
    Write(String),
}

/// An edit [`EditingDoc::save_docx`] refuses rather than regenerate markup for.
#[derive(Clone, Debug, PartialEq, Eq)]
#[non_exhaustive]
pub enum Unsupported {
    /// An edit to a part other than the main document body, such as a header, note or comment.
    Part {
        part: String,
    },
    /// A body part the save would have to write whole rather than splice, or in which it would drop
    /// markup of an edited paragraph that holds an XML comment, foreign element or the like.
    WholePart {
        part: String,
    },
    /// An edit inside a table cell, text box or content control.
    NestedParagraph,
    /// An edited body paragraph holds content the native projection does not lower yet.
    Paragraph {
        family: ProjectionFamily,
        kind: String,
        paragraph: usize,
    },
    /// The body holds markers the native projection does not lower yet, such as move ranges.
    Story {
        family: ProjectionFamily,
        kind: String,
    },
    Comments,
    /// Metadata edits outside the stories or a stamp without a core properties part.
    PackageMetadata,
    Sections,
    CreatedLists,
    StyleLanguages,
}

impl fmt::Display for Unsupported {
    fn fmt(&self, f: &mut fmt::Formatter<'_>) -> fmt::Result {
        match self {
            Self::Part { part } => write!(f, "an edit to {part}"),
            Self::WholePart { part } => write!(f, "a whole write of {part}"),
            Self::NestedParagraph => f.write_str("an edit inside a table cell or content control"),
            Self::Paragraph {
                family,
                kind,
                paragraph,
            } => write!(
                f,
                "body paragraph {paragraph} holding unprojected {family:?}/{kind}"
            ),
            Self::Story { family, kind } => write!(f, "body holding unprojected {family:?}/{kind}"),
            Self::Comments => f.write_str("comments"),
            Self::PackageMetadata => f.write_str("package metadata edits"),
            Self::Sections => f.write_str("a section edit"),
            Self::CreatedLists => f.write_str("a created list definition"),
            Self::StyleLanguages => f.write_str("a style language edit"),
        }
    }
}

impl fmt::Display for SessionSaveError {
    fn fmt(&self, f: &mut fmt::Formatter<'_>) -> fmt::Result {
        match self {
            Self::NoSource => f.write_str("the session was not opened from DOCX bytes"),
            Self::Unsupported(what) => write!(f, "the native session save does not write {what}"),
            Self::Projection(error) => write!(f, "{error}"),
            Self::RevisionIds(error) => write!(f, "{error}"),
            Self::Write(error) => f.write_str(error),
        }
    }
}

impl std::error::Error for SessionSaveError {}

impl From<Unsupported> for SessionSaveError {
    fn from(what: Unsupported) -> Self {
        Self::Unsupported(what)
    }
}

impl From<ProjectionError> for SessionSaveError {
    fn from(error: ProjectionError) -> Self {
        Self::Projection(error)
    }
}

impl From<ParagraphSavePlan> for S13ParagraphIds {
    fn from(plan: ParagraphSavePlan) -> Self {
        let spliced = |part: SplicedPart| S13SplicedPart {
            part: part.part,
            sha256: part.sha256,
            paragraphs: part
                .paragraphs
                .into_iter()
                .map(|(ordinal, _)| ordinal)
                .collect(),
            changed: part.changed,
            inserted: part
                .inserted
                .into_iter()
                .map(|anchor| match anchor {
                    SpliceAnchor::Before(ordinal) => S13SpliceAnchor::Before(ordinal),
                    SpliceAnchor::After(ordinal) => S13SpliceAnchor::After(ordinal),
                })
                .collect(),
            removed: part.removed,
            replaced: part.replaced,
            paragraph_patches: part.paragraph_patches,
            legacy_paragraphs: part.legacy_paragraphs,
            table_patches: part.table_patches,
            format_only: part.format_only,
            stayed: part.stayed,
            breaks: part.breaks,
        };
        Self {
            removed_comment_ids: Vec::new(),
            section_edits: None,
            assignments: plan
                .assignments
                .into_iter()
                .map(|(part, ordinal, para_id)| S13ParagraphId {
                    part,
                    ordinal,
                    para_id,
                })
                .collect(),
            patched_parts: plan
                .patched_parts
                .into_iter()
                .map(|(part, para_ids)| S13PatchedPart { part, para_ids })
                .collect(),
            spliced_parts: plan.spliced_parts.into_iter().map(spliced).collect(),
            whole_parts: plan
                .whole_parts
                .into_iter()
                .map(|part| S13WholePart {
                    part: part.part,
                    sha256: part.sha256,
                    changed: part.changed,
                })
                .collect(),
            touched_parts: plan
                .touched_parts
                .into_iter()
                .map(|(part, touched)| {
                    let unedited = plan.unedited_parts.iter().find(|(path, _)| *path == part);
                    let lines = plan.edited_parts.iter().find(|(path, _)| *path == part);
                    S13TouchedPart {
                        unedited: unedited.map_or_else(Vec::new, |(_, lines)| lines.clone()),
                        lines: lines.map(|(_, lines)| lines.clone()),
                        part,
                        touched,
                        opened: None,
                        names: Vec::new(),
                    }
                })
                .collect(),
            page_numbers: None,
            opened_watermarks: Vec::new(),
            opened_fields: Vec::new(),
        }
    }
}

pub(crate) struct PreparedSave {
    pub(crate) request: S13SaveRequest,
    session_revision_placeholders: BTreeSet<u64>,
    save_revision_ids: Arc<SaveRevisionIds>,
    pub(crate) spliced_body: Option<BodySourceCheck>,
}

impl PreparedSave {
    fn assign_revision_ids(
        &mut self,
        doc: &EditingDoc,
        original_parts: &[(String, Vec<u8>)],
    ) -> Result<(), SessionSaveError> {
        let mut saved = doc.saved_revision_ids.lock().unwrap();
        assign_projected_revision_ids(
            &mut self.request,
            &self.session_revision_placeholders,
            original_parts,
            &self.save_revision_ids,
            &mut saved.ledger,
        )
        .map_err(SessionSaveError::RevisionIds)?;
        for (&id, revision) in &self.save_revision_ids.explicit {
            let owner = saved.ledger.entry(id).or_default();
            if owner.as_ref() != Some(revision) {
                *owner = None;
            }
        }
        Ok(())
    }
}

pub(crate) struct BodySourceCheck {
    pub(crate) part: String,
    written: WrittenParagraphs,
    identities: ParagraphIdentities,
    page_numbers: Option<S13PageNumbers>,
}

impl BodySourceCheck {
    /// The source part `before` with the new page numbers.
    fn numbered<'a>(&self, before: &'a [u8]) -> Option<Cow<'a, [u8]>> {
        match &self.page_numbers {
            Some(numbers) => Some(Cow::Owned(numbers.write(before)?)),
            None => Some(Cow::Borrowed(before)),
        }
    }

    /// The session keys of the paragraphs with a new page number.
    fn renumbered(&self) -> HashSet<String> {
        let numbers = self
            .page_numbers
            .iter()
            .flat_map(|numbers| &numbers.paragraphs);
        let ordinals: HashSet<u32> = numbers.map(|(ordinal, _)| *ordinal).collect();
        let paragraphs = self.identities.paragraphs.iter().filter(|identity| {
            identity.source.as_ref().is_some_and(|source| {
                source.part_uri.trim_start_matches('/') == self.part
                    && ordinals.contains(&source.paragraph_ordinal)
            })
        });
        paragraphs
            .filter_map(|identity| match &identity.paragraph {
                ParagraphRef::Session { para_id, .. } => Some(para_id.clone()),
                _ => None,
            })
            .collect()
    }

    pub(crate) fn verify(
        self,
        parts: Option<(&[u8], &[u8])>,
        report: &S13SaveReport,
    ) -> Result<(), SessionSaveError> {
        let refusal = (self.written.keeps.values().next()).map(|(_, refusal)| refusal.clone());
        if report.kept_unchanged.contains_key(&self.part)
            || parts.and_then(|(before, saved)| {
                keeps_body_source(
                    &self.numbered(before)?,
                    saved,
                    &self.written,
                    &self.identities,
                    &self.part,
                )
            }) != Some(true)
        {
            return Err(refusal
                .unwrap_or(Unsupported::WholePart { part: self.part })
                .into());
        }
        Ok(())
    }
}

type KeptMarkup = Vec<(u32, Unsupported)>;

enum SaveTarget<'a> {
    Request(bool, Option<&'a mut KeptMarkup>),
    Native(&'a mut Option<SessionSave>),
}

impl EditingDoc {
    /// Saves the session as DOCX bytes over its source package; see [`Self::save_docx_with_options`].
    pub fn save_docx(&self) -> Result<SessionSave, SessionSaveError> {
        self.save_docx_with_options(&SessionSaveOptions::default())
    }

    /// Saves the session over its source package: unchanged parts and paragraphs keep their
    /// source bytes, edited body paragraphs are spliced in, and an unedited session returns them.
    /// A saved edit writes each content control that holds text alone as one paragraph, and what does
    /// not belong into it around the control.
    pub fn save_docx_with_options(
        &self,
        options: &SessionSaveOptions,
    ) -> Result<SessionSave, SessionSaveError> {
        let mut saved = self.save_docx_as_requested(options)?;
        let stamped = |part: &String| part == CORE_PROPERTIES_PART;
        if saved.report.changed_parts.iter().all(stamped) {
            return Ok(saved);
        }
        let joined = with_text_controls_joined(&saved.bytes).map_err(SessionSaveError::Write)?;
        if let Some((bytes, parts)) = joined {
            saved.bytes = bytes;
            let changed = &mut saved.report.changed_parts;
            for (part, lost) in parts {
                if let Err(at) = changed.binary_search(&part) {
                    changed.insert(at, part);
                }
                saved.report.structure_dropped.extend(lost);
            }
        }
        Ok(saved)
    }

    fn save_docx_as_requested(
        &self,
        options: &SessionSaveOptions,
    ) -> Result<SessionSave, SessionSaveError> {
        let mut result = self.as_opened(|| self.save_native(options, true));
        if matches!(&result, Err(SessionSaveError::Unsupported(_))) && self.tells_like_fields() {
            result = self.as_opened(|| self.save_native(options, false));
        }
        if !cfg!(target_family = "wasm")
            && let Err(SessionSaveError::Unsupported(Unsupported::Paragraph {
                family: ProjectionFamily::Fields,
                kind,
                paragraph,
            })) = &result
            && matches!(kind.as_str(), "image" | "sdt")
            && options.source_paragraphs.is_none()
            && options.revision_ids.is_empty()
            && !options.update_modified_date
            && options.modified_by.is_none()
            && !self.holds_pending_update()
            && let Some(saved) = self.save_inline_insertion(*paragraph, kind)
        {
            return Ok(saved);
        }
        result
    }

    /// Whether the plan writes a line from the model for a like field it took over, or says where a
    /// break belongs. A save that cannot write such a line copies it.
    #[doc(hidden)]
    pub fn tells_like_fields(&self) -> bool {
        let plan = |like_fields| {
            self.paragraph_save_plan_with_local_provenance(false, &mut 0, None, false, like_fields)
        };
        plan(true) != plan(false)
    }

    fn save_native(
        &self,
        options: &SessionSaveOptions,
        like_fields: bool,
    ) -> Result<SessionSave, SessionSaveError> {
        self.refuse_explicit_ids_beside_saved_ids(options)?;
        let index = self.source_index().ok_or(SessionSaveError::NoSource)?;
        let source = index.bytes();
        let unchanged = self.unchanged_since_seeded();
        let determinism = save_determinism(&index, options, unchanged);
        determinism
            .validate()
            .map_err(|error| SessionSaveError::Write(error.to_string()))?;
        let stamping = options.update_modified_date || options.modified_by.is_some();
        let mut bookmark = None;
        let Some(mut prepared) = self.prepare_save(
            options,
            &index,
            unchanged,
            determinism,
            SaveTarget::Native(&mut bookmark),
            like_fields,
        )?
        else {
            if let Some(saved) = bookmark {
                return Ok(saved);
            }
            let saved = if stamping {
                save_stamp(&source, options)?
            } else {
                SessionSave {
                    bytes: source.to_vec(),
                    report: SessionSaveReport::default(),
                }
            };
            if !options.revision_ids.is_empty() {
                self.saved_revision_ids.lock().unwrap().held_version = None;
            }
            return Ok(saved);
        };
        let version = self.version();
        let (bytes, report) = {
            let original_parts =
                ooxml_opc::unzip_parts(&source).map_err(SessionSaveError::Write)?;
            prepared.assign_revision_ids(self, &original_parts)?;
            let write = if prepared.request.selective.is_some() {
                write_docx_s13_parts_with_report
            } else {
                write_docx_s13_parts_with_complete_changes
            };
            write(prepared.request, &original_parts, Some(&source))
                .map_err(|error| SessionSaveError::Write(error.to_string()))?
        };
        let mut saved_parts: BTreeMap<_, _> = ooxml_opc::unzip_parts(&bytes)
            .map_err(SessionSaveError::Write)?
            .into_iter()
            .collect();
        if stamping {
            let core = saved_parts
                .get(CORE_PROPERTIES_PART)
                .ok_or(Unsupported::PackageMetadata)?;
            verify_core_stamp(core, options)?;
        }
        let original =
            RetainedPackage::from_bytes(source.clone()).map_err(SessionSaveError::Write)?;
        let mut spliced_body = prepared.spliced_body;
        let mut changed_parts = BTreeSet::new();
        for (position, (part, _)) in original.parts().enumerate() {
            ooxml_opc::progress::pulse();
            let Some(saved) = saved_parts.remove(part) else {
                changed_parts.insert(part.to_owned());
                continue;
            };
            let before = original
                .read(position)
                .or_else(|_| read_source_part(&source, part))
                .map_err(SessionSaveError::Write)?;
            if let Some(body) = spliced_body.take_if(|body| part == body.part.as_str()) {
                body.verify(Some((&before, &saved)), &report)?;
            }
            if before != saved {
                changed_parts.insert(part.to_owned());
            }
        }
        if let Some(body) = spliced_body {
            body.verify(None, &report)?;
        }
        changed_parts.extend(saved_parts.into_keys());
        let mut saved_revision_ids = self.saved_revision_ids.lock().unwrap();
        if !options.revision_ids.is_empty() || self.version() == version {
            saved_revision_ids.held_version = None;
        }
        Ok(SessionSave {
            bytes,
            report: SessionSaveReport {
                changed_parts: changed_parts.into_iter().collect(),
                kept_unchanged: report.kept_unchanged,
                kept_paragraphs: report.kept_paragraphs,
                structure_dropped: report.structure_dropped,
            },
        })
    }

    fn save_inline_insertion(&self, paragraph: usize, kind: &str) -> Option<SessionSave> {
        let version = self.version();
        let provenance = self.provenance_snapshot();
        let (key, proof) = provenance.single_body_insertion(self)?;
        let index = self.source_index()?;
        let path = index.body_part_path()?;
        let plan = self.paragraph_save_plan();
        let written = written_body_paragraphs(&plan, path, false).ok()?;
        let keys = self.body_keys().ok()?;
        let ordinal = *written.seeded.get(key)?;
        let [(part, touched)] = plan.touched_parts.as_slice() else {
            return None;
        };
        if keys.get(paragraph)? != key
            || part != path
            || touched.as_slice() != [ordinal]
            || written.changed.len() != 1
            || !written.changed.contains(key)
            || !written.inserted.is_empty()
            || !written.removed.is_empty()
            || !plan.section_spliced_parts.is_empty()
            || !plan.assignments.is_empty()
            || plan.patched_parts.iter().any(|(_, ids)| !ids.is_empty())
            || self.paragraph_identities().paragraphs.iter().any(|entry| {
                entry
                    .id_origin
                    .is_some_and(|origin| origin != crate::identity::ParagraphIdOrigin::Source)
            })
        {
            return None;
        }
        if !self.has_note_separator_state(&[]) {
            let seeded = self.note_separator_state().ok()??;
            if !self.has_note_separator_state(&seeded) {
                return None;
            }
        }
        let (insert, body) = InlineInsertion::recorded(self, paragraph, &proof, kind)?;
        let original = String::from_utf8(read_source_part(&index.bytes(), path).ok()?).ok()?;
        if UnusualSpots::find(&original)?.holds(ordinal) {
            return None;
        }
        let candidates = insert.candidates(&original, ordinal, kind)?;
        refuse_written_source_fields_in_xml(
            &index,
            path,
            &written,
            &keys,
            &BTreeSet::from([ordinal]),
            true,
            original.as_bytes(),
        )
        .ok()?;
        #[cfg(test)]
        INLINE_PROJECTIONS.set(INLINE_PROJECTIONS.get() + 1);
        let (mut output, _, _) = self
            .project_document_for_native_save(&ProjectionInput::default())
            .ok()?;
        output.deferred.retain(|item| {
            !(item.story_id == BODY_STORY
                && item.paragraph == Some(paragraph)
                && item.family == ProjectionFamily::Fields
                && item.kind == kind)
        });
        refuse_deferrals(&output, &keys, &written, false).ok()?;
        refuse_spanning_fields(&output, &keys, &written).ok()?;
        if !output.created_list_sites.is_empty() || !output.session_revision_placeholders.is_empty()
        {
            return None;
        }
        let mut projected = output.document.package;
        normalize_inline_runs(&mut projected, ordinal, kind)?;
        {
            let txn = self.yrs_doc().transact();
            if self.version() != version {
                return None;
            }
            InlineInsertion::verify_seed(&body, &txn, &index)?;
        }
        drop(body);
        let saved = InlineInsertion::save(&index, ordinal, kind, projected, candidates)?;
        if self.version() != version {
            return None;
        }
        self.saved_revision_ids.lock().unwrap().held_version = None;
        Some(saved)
    }

    /// The package write [`Self::save_docx_with_options`] makes over the source parts; `None`
    /// when it returns the source bytes.
    // Used by betteroffice-docx; not part of the stable API.
    #[doc(hidden)]
    pub fn save_docx_request(
        &self,
        options: &SessionSaveOptions,
    ) -> Result<Option<S13SaveRequest>, SessionSaveError> {
        self.save_docx_request_with_body_check(options)
            .map(|prepared| prepared.map(|prepared| prepared.request))
    }

    /// For betteroffice-agents, no promise. Without `like_fields` a line that took over a like
    /// field of a deleted one is copied, see [`Self::tells_like_fields`].
    #[doc(hidden)]
    pub fn save_docx_request_with_kept_markup(
        &self,
        options: &SessionSaveOptions,
        like_fields: bool,
    ) -> Result<Option<(S13SaveRequest, KeptMarkup)>, SessionSaveError> {
        let mut kept = Vec::new();
        let prepared = self
            .prepare_request(options, Some(&mut kept), like_fields)
            .map_err(|error| match kept.first() {
                Some((_, refusal)) => refusal.clone().into(),
                None => error,
            })?;
        Ok(prepared.map(|prepared| (prepared.request, kept)))
    }

    fn refuse_explicit_ids_beside_saved_ids(
        &self,
        options: &SessionSaveOptions,
    ) -> Result<(), SessionSaveError> {
        if options.revision_ids.is_empty() {
            return Ok(());
        }
        if self
            .saved_revision_ids
            .lock()
            .unwrap()
            .held_version
            .is_some()
        {
            return Err(SessionSaveError::Write(
                "explicit revision ids need a session that holds no saved revision ids".to_owned(),
            ));
        }
        Ok(())
    }

    pub(crate) fn save_docx_request_with_body_check(
        &self,
        options: &SessionSaveOptions,
    ) -> Result<Option<PreparedSave>, SessionSaveError> {
        self.prepare_request(options, None, true)
    }

    fn prepare_request(
        &self,
        options: &SessionSaveOptions,
        kept: Option<&mut KeptMarkup>,
        like_fields: bool,
    ) -> Result<Option<PreparedSave>, SessionSaveError> {
        self.refuse_explicit_ids_beside_saved_ids(options)?;
        let retain_plain_text_edits = options.seed.is_none()
            && options.source_paragraphs.is_none()
            && options.revision_ids.is_empty();
        let source = self.source_index().ok_or(SessionSaveError::NoSource)?;
        let unchanged = self.unchanged_since_seeded();
        let determinism = save_determinism(&source, options, unchanged);
        let unchanged = unchanged && !options.update_modified_date && options.modified_by.is_none();
        if !retain_plain_text_edits || unchanged {
            determinism
                .validate()
                .map_err(|error| SessionSaveError::Write(error.to_string()))?;
        }
        if unchanged && retain_plain_text_edits {
            return Ok(None);
        }
        let version = self.version();
        let mut kept = kept;
        let mut prepare = |like_fields| {
            let determinism = determinism.clone();
            if let Some(kept) = kept.as_deref_mut() {
                kept.clear();
            }
            let target = SaveTarget::Request(retain_plain_text_edits, kept.as_deref_mut());
            self.prepare_save(
                options,
                &source,
                unchanged,
                determinism,
                target,
                like_fields,
            )
        };
        let mut prepared = match prepare(like_fields) {
            Err(SessionSaveError::Unsupported(_)) if like_fields && self.tells_like_fields() => {
                prepare(false)
            }
            prepared => prepared,
        }?;
        if let Some(prepared) = &mut prepared {
            let parts = if prepared.session_revision_placeholders.is_empty() {
                Vec::new()
            } else {
                ooxml_opc::unzip_parts(&source.bytes()).map_err(SessionSaveError::Write)?
            };
            prepared.assign_revision_ids(self, &parts)?;
        }
        let mut saved = self.saved_revision_ids.lock().unwrap();
        if !options.revision_ids.is_empty() {
            saved.held_version = None;
        } else if prepared.is_some() && self.version() == version {
            saved.held_version = Some(version);
        }
        Ok(prepared)
    }

    fn prepare_save(
        &self,
        options: &SessionSaveOptions,
        source: &SourceIndex,
        unchanged: bool,
        determinism: SerializerDeterminism,
        target: SaveTarget<'_>,
        like_fields: bool,
    ) -> Result<Option<PreparedSave>, SessionSaveError> {
        let native = matches!(target, SaveTarget::Native(_));
        if options.source_paragraphs.is_some() || !options.revision_ids.is_empty() {
            let part = source.body_part_path().ok_or_else(|| {
                SessionSaveError::Write("the source package has no main document part".to_owned())
            })?;
            let package =
                RetainedPackage::from_bytes(source.bytes()).map_err(SessionSaveError::Write)?;
            let body = validate_source_options(&package, source, part, options)?;
            if let Some(sources) = &options.source_paragraphs {
                self.refuse_comment_edits(true)?;
                if unchanged {
                    return Ok(None);
                }
                return self
                    .source_paragraphs_request(options, sources, body, source, part, determinism)
                    .map(Some);
            }
        }
        if unchanged {
            return Ok(None);
        }
        let prefix = if native && self.refuse_comment_edits(false).is_err() {
            self.refuse_comment_edits(true)?;
            self.refuse_unseen_comment_edits()?;
            Some(source.before_first_comment().ok_or(Unsupported::Comments)?)
        } else {
            self.refuse_comment_edits(false)?;
            None
        };
        self.refuse_session_state(false)?;
        let identities = self.paragraph_identities();
        let mut page_numbers = None;
        let mut plan = self.paragraph_save_plan_with_local_provenance(
            prefix.is_some(),
            &mut 0,
            Some(&mut page_numbers),
            !cfg!(target_family = "wasm"),
            like_fields,
        );
        let body_part = body_part(&identities);
        let retain_plain_text_edits = matches!(target, SaveTarget::Request(true, _));
        let mut written = written_body_paragraphs(&plan, &body_part, retain_plain_text_edits)?;
        if let Some(keys) = prefix {
            if !text_before_comments(&plan, &body_part, &keys)
                || !self.matches_selective_save_seed(source, &written.changed, true)
            {
                return Err(Unsupported::Comments.into());
            }
            written.later_comments = true;
            for key in &written.changed {
                let keeps = (Keeps::AllButText, Unsupported::Comments);
                written.keeps.insert(written.seeded[key], keeps);
            }
        }
        if let Some(kind) = self.first_unseeded_story() {
            return Err(Unsupported::Story {
                family: ProjectionFamily::StoriesAux,
                kind,
            }
            .into());
        }
        let (mut output, source_model, save_revision_ids) =
            self.project_document_for_native_save(&projection_input(options, None))?;
        let source_body = &source_model.document.package.document;
        if !written.removed.is_empty()
            && source_body.content.iter().any(|block| {
                let BlockContent::Paragraph(paragraph) = block else {
                    return false;
                };
                paragraph.section_properties.is_some()
                    && paragraph
                        .source_ordinal
                        .is_none_or(|ordinal| written.removed.contains(&ordinal))
            })
        {
            return Err(Unsupported::Sections.into());
        }
        let keys = self.body_keys()?;
        if !cfg!(target_family = "wasm") {
            let content = &mut output.document.package.document.content;
            let set = set_model_boxes(content, &source_body.content, &written.boxes);
            let mut boxes = written.boxes.iter();
            if let Some((key, _)) = boxes.find(|(_, (ordinal, _))| !set.contains(ordinal)) {
                return Err(match keys.iter().position(|live| live == key) {
                    Some(paragraph) => Unsupported::Paragraph {
                        family: ProjectionFamily::Fields,
                        kind: "sdt".to_owned(),
                        paragraph,
                    },
                    None => Unsupported::NestedParagraph,
                }
                .into());
            }
        }
        let closers: Vec<_> = output
            .deferred
            .iter()
            .filter(|deferred| {
                native && deferred.story_id == BODY_STORY && deferred.kind == "sectionRanges"
            })
            .filter_map(|deferred| keys.get(deferred.paragraph?))
            .filter(|key| written.writes(key))
            .collect();
        let section_edit = !closers.is_empty();
        if section_edit {
            // A paragraph joined with or split from the one that ends a section moves its end.
            if !written.inserted.is_empty() || !written.removed.is_empty() {
                return Err(Unsupported::Sections.into());
            }
            let patches = plan
                .spliced_parts
                .iter()
                .filter(|part| part.part == body_part);
            let plain: BTreeSet<u32> = patches
                .flat_map(|part| &part.paragraph_patches)
                .filter(|patch| types_plain_text(patch))
                .map(|patch| patch.ordinal)
                .collect();
            for key in closers {
                (written.seeded.get(key))
                    .filter(|ordinal| plain.contains(ordinal))
                    .ok_or(Unsupported::Sections)?;
            }
            // Beside such a paragraph every other changed one keeps its bytes as well.
            for key in &written.changed {
                let keeps = (Keeps::AllButText, Unsupported::Sections);
                written.keeps.insert(written.seeded[key], keeps);
            }
            self.refuse_paragraph_section_edits(&source_body.content, &keys)?;
            let plain = written_body_paragraphs(&plan, &body_part, true)?.plain_text;
            written.plain_text = plain
                .into_iter()
                .filter(|(key, _)| keys.contains(key))
                .collect();
        }
        let deferrals = refuse_deferrals(&output, &keys, &written, false);
        let bookmark = if !cfg!(target_family = "wasm")
            && let Err(refusal) = &deferrals
            && let SaveTarget::Request(_, Some(kept)) = target
        {
            let Some(part) = plan
                .spliced_parts
                .iter()
                .find(|part| part.part == body_part)
            else {
                return Err(refusal.clone().into());
            };
            // Once a paragraph is written, the one that holds the other end of a permission range
            // beside it can be deleted.
            let body = read_source_part(&source.bytes(), &body_part).ok();
            let body = (body.as_deref()).and_then(|body| std::str::from_utf8(body).ok());
            let Some(body) =
                body.filter(|xml| !xml.contains("permStart") && !xml.contains("permEnd"))
            else {
                return Err(refusal.clone().into());
            };
            let candidates = text_patch_markup(
                &mut output,
                &keys,
                &written,
                part,
                &self.seeded_ordinals(BODY_STORY),
                (&source_body.content, body),
            );
            if refuse_deferrals(&output, &keys, &written, false).is_err() {
                return Err(refusal.clone().into());
            }
            *kept = candidates;
            None
        } else if let Err(refusal) = deferrals {
            let (slot, paragraph) = match (target, &refusal) {
                (
                    SaveTarget::Native(slot),
                    Unsupported::Paragraph {
                        family: ProjectionFamily::Markers,
                        kind,
                        paragraph,
                    },
                ) if kind == "bookmarks"
                    && !options.update_modified_date
                    && options.modified_by.is_none()
                    && options.revision_ids.is_empty()
                    && options.source_paragraphs.is_none()
                    && !self.holds_pending_update()
                    && !section_edit =>
                {
                    (slot, *paragraph)
                }
                _ => return Err(refusal.into()),
            };
            let key = &keys[paragraph];
            let ordinal = *written.seeded.get(key).ok_or_else(|| refusal.clone())?;
            let package = &output.document.package;
            let source_package = &source_model.document.package;
            if !bookmark_plan(&plan, &body_part, ordinal, key)
                || source.body_part_path() != Some(body_part.as_str())
                || !output.session_revision_placeholders.is_empty()
                || package.numbering != source_package.numbering
                || package.settings != source_package.settings
                || package.document.comments != source_body.comments
            {
                return Err(refusal.into());
            }
            let projected = package
                .document
                .content
                .iter()
                .filter_map(|block| match block {
                    BlockContent::Paragraph(p) => Some(p),
                    _ => None,
                })
                .nth(paragraph)
                .filter(|p| p.source_ordinal == Some(ordinal))
                .ok_or_else(|| refusal.clone())?;
            let original =
                source_paragraph(&source_body.content, ordinal).ok_or_else(|| refusal.clone())?;
            let allocated = bookmark_allocation(&identities, key).ok_or_else(|| refusal.clone())?;
            if projected.para_id.as_deref() != allocated.or(original.para_id.as_deref()) {
                return Err(refusal.into());
            }
            output.deferred.retain(|entry| {
                entry.block
                    || entry.story_id != BODY_STORY
                    || entry.paragraph != Some(paragraph)
                    || entry.family != ProjectionFamily::Markers
                    || entry.kind != "bookmarks"
            });
            if refuse_deferrals(&output, &keys, &written, false).is_err() {
                return Err(refusal.into());
            }
            Some((slot, refusal, key, original, allocated.map(str::to_owned)))
        } else {
            None
        };
        let prepare = |mut output: ProjectionOutput| -> Result<_, SessionSaveError> {
            refuse_spanning_fields(&output, &keys, &written)?;
            if !output.created_list_sites.is_empty() {
                return Err(Unsupported::CreatedLists.into());
            }
            if !written.removed.is_empty()
                && !written.removed.is_subset(&self.seeded_ordinals(BODY_STORY))
            {
                return Err(Unsupported::NestedParagraph.into());
            }
            let top_level: BTreeSet<&str> = keys.iter().map(String::as_str).collect();
            let nested =
                self.retained_paragraph_text(&identities, &top_level, &written, &body_part)?;
            retain_nested_text(&mut output.document.package.document.content, nested)?;
            let synthetic = synthetic_keys(&identities);
            if let Some(part) = plan
                .spliced_parts
                .iter()
                .find(|part| part.part == body_part)
            {
                refuse_written_source_fields(
                    source,
                    &body_part,
                    &written,
                    &keys,
                    part.changed.iter().copied(),
                    true,
                )?;
            }
            validate_core_stamp(source, options)?;
            let origins = std::mem::take(&mut plan.field_origins)
                .into_iter()
                .collect();
            let request = save_request(
                output.document,
                &keys,
                &synthetic,
                &written,
                determinism,
                save_options(options),
                S13ParagraphIds {
                    page_numbers: page_numbers.clone(),
                    ..plan.into()
                },
                origins,
            )?;
            Ok((request, output.session_revision_placeholders))
        };
        let (request, session_revision_placeholders) = prepare(output).map_err(|error| {
            bookmark
                .as_ref()
                .map_or(error, |(_, refusal, ..)| refusal.clone().into())
        })?;
        let body = BodySourceCheck {
            part: body_part,
            written,
            identities,
            page_numbers,
        };
        if let Some((slot, refusal, key, original, allocated)) = bookmark {
            *slot = Some(
                self.save_bookmark(source, body, original, key, allocated.as_deref())
                    .ok_or(refusal)?,
            );
            return Ok(None);
        }
        Ok(Some(PreparedSave {
            request,
            session_revision_placeholders,
            save_revision_ids,
            spliced_body: Some(body),
        }))
    }

    fn retained_paragraph_text(
        &self,
        identities: &ParagraphIdentities,
        top_level: &BTreeSet<&str>,
        written: &WrittenParagraphs,
        body_part: &str,
    ) -> Result<BTreeMap<u32, (String, bool)>, SessionSaveError> {
        let mut nested = BTreeMap::new();
        for key in written
            .changed
            .iter()
            .filter(|key| !top_level.contains(key.as_str()) && !written.boxes.contains_key(*key))
        {
            let (ordinal, inherited) = *written
                .plain_text
                .get(key)
                .ok_or(Unsupported::NestedParagraph)?;
            let story = identities
                .paragraphs
                .iter()
                .find_map(|identity| {
                    let source = identity.source.as_ref()?;
                    let ParagraphRef::Session { story, para_id } = &identity.paragraph else {
                        return None;
                    };
                    (para_id == key
                        && source.paragraph_ordinal == ordinal
                        && source.part_uri.trim_start_matches('/') == body_part)
                        .then_some(story)
                })
                .ok_or(Unsupported::NestedParagraph)?;
            let paragraphs =
                self.paragraphs(story)
                    .map_err(|error| ProjectionError::StoryRead {
                        story_id: story.clone(),
                        error,
                    })?;
            let paragraph = paragraphs
                .into_iter()
                .find(|paragraph| &paragraph.para_id == key)
                .ok_or(Unsupported::NestedParagraph)?;
            nested.insert(ordinal, (paragraph.text, inherited));
        }
        Ok(nested)
    }

    /// A write of only the main-document paragraphs `sources` addresses, each from its body
    /// block in the projection; every other byte keeps the source.
    fn source_paragraphs_request(
        &self,
        options: &SessionSaveOptions,
        sources: &S13SourceParagraphs,
        body: SelectiveBody,
        source_index: &SourceIndex,
        part: &str,
        determinism: SerializerDeterminism,
    ) -> Result<PreparedSave, SessionSaveError> {
        let SelectiveBody {
            ordinals: source_ordinals,
            property_children,
            comment_touches_selection,
        } = body;
        self.refuse_session_state(true)?;
        if comment_touches_selection && self.refuse_comment_edits(false).is_err() {
            return Err(Unsupported::Comments.into());
        }
        let keys = self.body_keys()?;
        let identities = self.paragraph_identities();
        let synthetic = synthetic_keys(&identities);
        let ordinals: BTreeMap<_, _> = identities
            .paragraphs
            .iter()
            .filter_map(|identity| {
                let ParagraphRef::Session { story, para_id } = &identity.paragraph else {
                    return None;
                };
                let source = identity.source.as_ref()?;
                (story == BODY_STORY
                    && source
                        .part_uri
                        .trim_start_matches('/')
                        .eq_ignore_ascii_case(part))
                .then_some((para_id.as_str(), source.paragraph_ordinal))
            })
            .collect();
        let diverged = || {
            SessionSaveError::Write(
                "the live body paragraphs have moved from their source blocks".to_owned(),
            )
        };
        if !keys
            .iter()
            .filter(|key| !synthetic.contains(*key))
            .map(|key| ordinals.get(key.as_str()).copied())
            .eq(source_ordinals.iter().flatten().copied().map(Some))
        {
            return Err(diverged());
        }
        let selected: BTreeSet<_> = sources
            .paragraphs
            .iter()
            .map(|source| source_ordinals[source.block])
            .collect();
        let mut written = WrittenParagraphs {
            seeded: ordinals
                .iter()
                .map(|(&key, &ordinal)| (key.to_owned(), ordinal))
                .collect(),
            changed: keys
                .iter()
                .filter(|key| selected.contains(&ordinals.get(key.as_str()).copied()))
                .cloned()
                .collect(),
            property_children,
            ..WrittenParagraphs::default()
        };
        if !self.matches_selective_save_seed(source_index, &written.changed, false) {
            return Err(SessionSaveError::Write(
                "the live document has changes outside the selected paragraph runs".to_owned(),
            ));
        }
        let (output, _, save_revision_ids) = self.project_document_for_native_save(
            &projection_input(options, Some(BTreeSet::from([BODY_STORY.to_owned()]))),
        )?;
        if output.deferred.iter().any(|deferral| {
            deferral.story_id == BODY_STORY
                && deferral.paragraph.is_none()
                && deferral.kind == "commentRanges"
        }) {
            self.refuse_unseen_comment_edits()?;
            let paragraphs =
                self.paragraphs(BODY_STORY)
                    .map_err(|error| ProjectionError::StoryRead {
                        story_id: BODY_STORY.to_owned(),
                        error,
                    })?;
            for paragraph in paragraphs {
                if written.changed.contains(&paragraph.para_id) {
                    let keeps = Keeps::AllButSuggestions(paragraph.text);
                    let ordinal = written.seeded[&paragraph.para_id];
                    written
                        .keeps
                        .insert(ordinal, (keeps, Unsupported::Comments));
                }
            }
        }
        let content = &output.document.package.document.content;
        self.refuse_paragraph_section_edits(content, &keys)?;
        if content
            .iter()
            .filter(|block| matches!(block, BlockContent::Paragraph(_)))
            .count()
            != keys.len()
        {
            return Err(diverged());
        }
        for source in &sources.paragraphs {
            let paragraph = content
                .get(..source.block)
                .filter(|_| matches!(content.get(source.block), Some(BlockContent::Paragraph(_))))
                .map(|before| {
                    before
                        .iter()
                        .filter(|block| matches!(block, BlockContent::Paragraph(_)))
                        .count()
                })
                .and_then(|index| keys.get(index))
                .ok_or_else(|| {
                    SessionSaveError::Write(format!(
                        "body block {} is not a session paragraph",
                        source.block
                    ))
                })?;
            if ordinals.get(paragraph.as_str()).copied() != source_ordinals[source.block] {
                return Err(diverged());
            }
        }
        refuse_deferrals(&output, &keys, &written, true)?;
        refuse_spanning_fields(&output, &keys, &written)?;
        if !output.created_list_sites.is_empty() {
            return Err(Unsupported::CreatedLists.into());
        }
        refuse_written_source_fields(
            source_index,
            part,
            &written,
            &keys,
            selected.into_iter().flatten(),
            false,
        )?;
        validate_core_stamp(source_index, options)?;
        let ProjectionOutput {
            document,
            session_revision_placeholders,
            ..
        } = output;
        let mut request = package_request(document.package, determinism, save_options(options));
        request.selective = Some(S13SelectiveSave {
            changed_para_ids: Vec::new(),
            source_paragraphs: Some(sources.clone()),
        });
        Ok(PreparedSave {
            request,
            session_revision_placeholders,
            save_revision_ids,
            spliced_body: Some(BodySourceCheck {
                part: part.to_owned(),
                written,
                identities,
                page_numbers: None,
            }),
        })
    }

    fn refuse_comment_edits(&self, selective: bool) -> Result<(), Unsupported> {
        let source = self.source_metadata();
        if !selective {
            let txn = self.doc.transact();
            if txn
                .get_map(crate::COMMENTS)
                .is_some_and(|comments| comments.len(&txn) != 0)
                || source
                    .as_ref()
                    .is_some_and(|source| !source.read().seeded_comments.is_empty())
            {
                return Err(Unsupported::Comments);
            }
            return Ok(());
        }
        let comments = self.list_comments().map_err(|_| Unsupported::Comments)?;
        if let Some(source) = source {
            let read = source.read();
            if read.comment_writes.snapshot().is_empty()
                && comments.len() == read.seeded_comments.len()
                && comments
                    .iter()
                    .all(|comment| read.seeded_comments.contains(&comment.id))
            {
                return Ok(());
            }
        } else if comments.is_empty() {
            return Ok(());
        }
        Err(Unsupported::Comments)
    }

    /// Refuses a session that loaded its comments from another one: a value written back to what an
    /// unwritten comment holds does not show there.
    fn refuse_unseen_comment_edits(&self) -> Result<(), Unsupported> {
        let source = self.source_metadata().ok_or(Unsupported::Comments)?;
        (source.read().comment_writes.complete())
            .then_some(())
            .ok_or(Unsupported::Comments)
    }

    fn refuse_session_state(&self, selective: bool) -> Result<(), Unsupported> {
        if !selective {
            let source = self.source_metadata();
            let txn = self.doc.transact();
            if !source.as_ref().map_or_else(
                || {
                    txn.get_map(crate::RAW_INLINES)
                        .is_none_or(|marks| marks.len(&txn) == 0)
                },
                |source| source.raw_marks_match(&txn),
            ) {
                return Err(Unsupported::PackageMetadata);
            }
        }
        if self.section_margins_json() != "{}" {
            return Err(Unsupported::Sections);
        }
        if self.part_metadata_json() != "{}" || self.document_properties_json() != "{}" {
            return Err(Unsupported::PackageMetadata);
        }
        if self.style_languages_json() != "{}" {
            return Err(Unsupported::StyleLanguages);
        }
        if !self.created_list_definitions().is_empty() {
            return Err(Unsupported::CreatedLists);
        }
        Ok(())
    }

    fn refuse_paragraph_section_edits(
        &self,
        content: &[BlockContent],
        keys: &[String],
    ) -> Result<(), Unsupported> {
        let mut source = content
            .iter()
            .filter_map(|block| match block {
                BlockContent::Paragraph(paragraph) => Some(paragraph),
                _ => None,
            })
            .zip(keys)
            .filter_map(|(paragraph, key)| {
                Some((key.as_str(), paragraph.section_properties.as_ref()?))
            });
        let sections = self.list_sections().map_err(|_| Unsupported::Sections)?;
        let same = sections
            .iter()
            .filter(|section| section.closing_paragraph_id != "final")
            .all(|section| {
                source.next().is_some_and(|(key, properties)| {
                    key == section.closing_paragraph_id
                        && serde_json::to_value(properties)
                            .is_ok_and(|value| json_equal(&value, &section.authored))
                })
            });
        if !same || source.next().is_some() {
            return Err(Unsupported::Sections);
        }
        Ok(())
    }

    fn body_keys(&self) -> Result<Vec<String>, SessionSaveError> {
        let segments =
            self.story_segments(BODY_STORY)
                .map_err(|error| ProjectionError::StoryRead {
                    story_id: BODY_STORY.to_owned(),
                    error,
                })?;
        Ok(segments
            .into_iter()
            .filter_map(|segment| match segment.content {
                SegmentContent::Pilcrow(properties) => Some(properties.para_id),
                _ => None,
            })
            .collect())
    }
}

#[derive(Default)]
struct SelectiveBody {
    comment_touches_selection: bool,
    ordinals: Vec<Option<u32>>,
    property_children: BTreeMap<u32, u32>,
}

fn validate_source_options(
    package: &RetainedPackage,
    source: &SourceIndex,
    part: &str,
    options: &SessionSaveOptions,
) -> Result<SelectiveBody, SessionSaveError> {
    let (bytes, document) = read_source_xml(package, part, &source.parse_limits)?;
    let root = document.root().ok_or_else(|| {
        SessionSaveError::Write("the main document part has no root element".to_owned())
    })?;
    let mut mapped = BTreeSet::new();
    for ids in options.revision_ids.values() {
        for id in [ids.insertion, ids.deletion].into_iter().flatten() {
            if id > i32::MAX as u32 {
                return Err(SessionSaveError::Write(format!(
                    "mapped revision id {id} exceeds the Word revision id range"
                )));
            }
            if !mapped.insert(id) {
                return Err(SessionSaveError::Write(format!(
                    "mapped revision id {id} is shared by multiple revisions"
                )));
            }
        }
    }
    if !mapped.is_empty() {
        refuse_mapped_id_collision(root, &mapped, false)?;
        for path in source
            .story_part_paths()
            .filter(|path| !path.eq_ignore_ascii_case(part))
        {
            let (_, document) = read_source_xml(package, path, &source.parse_limits)?;
            if let Some(root) = document.root() {
                refuse_mapped_id_collision(root, &mapped, true)?;
            }
        }
    }
    let Some(sources) = &options.source_paragraphs else {
        return Ok(SelectiveBody::default());
    };
    if !format!("{:x}", crate::sha256::digest(&bytes)).eq_ignore_ascii_case(&sources.part_sha256) {
        return Err(SessionSaveError::Write(
            "the main document part is not the one the source paragraphs address".to_owned(),
        ));
    }
    let (body_index, body) = root
        .child_elements()
        .enumerate()
        .find(|(_, element)| element.matches_name("w", "body"))
        .ok_or_else(|| SessionSaveError::Write("the main document part has no body".to_owned()))?;
    let body_index = body_index as u32;
    let blocks = story_block_elements(body);
    let mut selected = BTreeSet::new();
    let mut property_children = BTreeMap::new();
    for source in &sources.paragraphs {
        let block = blocks
            .get(source.block)
            .filter(|(path, _)| source.path.split_first() == Some((&body_index, path.as_slice())))
            .and_then(|(_, element)| Some((element.paragraph_ordinal?, *element)));
        let Some((ordinal, element)) = block.filter(|_| selected.insert(source.block)) else {
            return Err(SessionSaveError::Write(format!(
                "body block {} is not a unique paragraph at the addressed path",
                source.block
            )));
        };
        if let Some(child) = element
            .child_elements()
            .position(|child| child.matches_name("w", "pPr"))
        {
            property_children.insert(ordinal, child as u32);
        }
    }
    let mut selected_ordinals = BTreeSet::new();
    for &index in &selected {
        if let Some(ordinal) = blocks[index].1.paragraph_ordinal {
            selected_ordinals.insert(ordinal);
        }
    }
    let mut open_ranges = BTreeSet::new();
    let mut pending = vec![(body, false)];
    let mut comment_touches_selection = false;
    while let Some((node, inside)) = pending.pop() {
        let selected_node = inside
            || node
                .paragraph_ordinal
                .is_some_and(|ordinal| selected_ordinals.contains(&ordinal));
        if selected_node
            && (!open_ranges.is_empty()
                || matches!(
                    node.local_name(),
                    "commentRangeStart" | "commentRangeEnd" | "commentReference"
                ))
        {
            comment_touches_selection = true;
            break;
        }
        if let Some(id) = node.parse_numeric_attribute(Some("w"), "id", 1.0) {
            if node.matches_name("w", "commentRangeStart") {
                open_ranges.insert(id.to_bits());
            } else if node.matches_name("w", "commentRangeEnd") {
                open_ranges.remove(&id.to_bits());
            }
        }
        let offset = pending.len();
        pending.extend(node.child_elements().map(|child| (child, selected_node)));
        pending[offset..].reverse();
    }
    Ok(SelectiveBody {
        comment_touches_selection,
        ordinals: blocks
            .iter()
            .map(|(_, element)| element.paragraph_ordinal)
            .collect(),
        property_children,
    })
}

fn read_source_xml(
    package: &RetainedPackage,
    part: &str,
    limits: &ParseLimits,
) -> Result<(Vec<u8>, XmlDocument), SessionSaveError> {
    let index = package
        .parts()
        .position(|(name, _)| name.eq_ignore_ascii_case(part))
        .ok_or_else(|| SessionSaveError::Write(format!("the source package has no {part}")))?;
    let bytes = package.read(index).map_err(SessionSaveError::Write)?;
    let document = parse_xml(&bytes, part, &mut ParseBudget::new(limits))
        .map_err(|error| SessionSaveError::Write(error.to_string()))?;
    Ok((bytes, document))
}

fn refuse_mapped_id_collision(
    root: &XmlElement,
    mapped: &BTreeSet<u32>,
    revisions_only: bool,
) -> Result<(), SessionSaveError> {
    let mut ns = Namespaces::default();
    let mut pending = vec![(root, None)];
    while let Some((element, scope)) = pending.pop() {
        if let Some(scope) = scope {
            ns.leave(scope);
            continue;
        }
        let scope = ns.enter(element);
        if (!revisions_only || ns.w_local(element).is_some_and(is_revision))
            && let Some(id) = word_ids(element, &ns).find(|id| mapped.contains(id))
        {
            return Err(SessionSaveError::Write(format!(
                "mapped revision id {id} already exists in the source document"
            )));
        }
        pending.push((element, Some(scope)));
        pending.extend(
            element
                .children
                .iter()
                .rev()
                .filter_map(|child| match child {
                    XmlNode::Element(child) => Some((child, None)),
                    _ => None,
                }),
        );
    }
    Ok(())
}

fn save_determinism(
    source: &SourceIndex,
    options: &SessionSaveOptions,
    unchanged: bool,
) -> SerializerDeterminism {
    SerializerDeterminism {
        seed: options.seed.clone().unwrap_or_else(|| {
            if unchanged {
                source.package_digest().to_owned()
            } else {
                crate::seed::package_digest(&source.bytes())
            }
        }),
        now: options.now.clone(),
    }
}

fn core_properties_index(parts: &[(String, Vec<u8>)]) -> Result<usize, Unsupported> {
    parts
        .iter()
        .position(|(name, _)| name == CORE_PROPERTIES_PART)
        .ok_or(Unsupported::PackageMetadata)
}

fn parse_core_properties(core: &[u8]) -> Result<XmlDocument, Unsupported> {
    let limits = ParseLimits::default();
    let document = parse_xml(core, CORE_PROPERTIES_PART, &mut ParseBudget::new(&limits))
        .map_err(|_| Unsupported::PackageMetadata)?;
    if document.roots.len() != 1 {
        return Err(Unsupported::PackageMetadata);
    }
    Ok(document)
}

fn core_stamp_source<'a>(
    core: &'a [u8],
    options: &SessionSaveOptions,
) -> Result<&'a str, Unsupported> {
    let xml = std::str::from_utf8(core).map_err(|_| Unsupported::PackageMetadata)?;
    let document = parse_core_properties(core)?;
    let root = document.root().ok_or(Unsupported::PackageMetadata)?;
    let closing = "</cp:coreProperties>";
    if root.name != "cp:coreProperties"
        || root.attribute_any(&["xmlns:cp"]) != Some(CORE_PROPERTIES_NS)
        || !element_span(xml, &[]).is_some_and(|span| xml[span].ends_with(closing))
        || xml.matches(closing).count() != 1
        || (options.update_modified_date
            && (root.attribute_any(&["xmlns:dcterms"]) != Some(DCTERMS_NS)
                || root.attribute_any(&["xmlns:xsi"]) != Some(XSI_NS)))
    {
        return Err(Unsupported::PackageMetadata);
    }
    for (name, local, requested) in [
        ("dcterms:modified", "modified", options.update_modified_date),
        (
            "cp:lastModifiedBy",
            "lastModifiedBy",
            options.modified_by.is_some(),
        ),
    ] {
        if requested {
            let direct = root.children_by_local_name(local).count();
            if direct > 1 || xml.matches(&format!("<{name}")).count() != direct {
                return Err(Unsupported::PackageMetadata);
            }
        }
    }
    Ok(xml)
}

fn verify_core_stamp(core: &[u8], options: &SessionSaveOptions) -> Result<(), Unsupported> {
    let document = parse_core_properties(core)?;
    let root = document.root().ok_or(Unsupported::PackageMetadata)?;
    let modified_by = options
        .modified_by
        .as_deref()
        .map(crate::ops::text::xml_text);
    for (name, value) in [
        (
            "dcterms:modified",
            options.update_modified_date.then_some(options.now.as_str()),
        ),
        ("cp:lastModifiedBy", modified_by.as_deref()),
    ] {
        let Some(value) = value else { continue };
        let mut children = root.child_elements().filter(|child| child.name == name);
        if !children.next().is_some_and(|child| {
            child.child_elements().next().is_none()
                && child.text_content() == value
                && (name != "dcterms:modified"
                    || child.attribute_any(&["xsi:type"]) == Some("dcterms:W3CDTF"))
        }) || children.next().is_some()
        {
            return Err(Unsupported::PackageMetadata);
        }
    }
    Ok(())
}

fn validate_core_stamp(
    source: &SourceIndex,
    options: &SessionSaveOptions,
) -> Result<(), SessionSaveError> {
    if options.update_modified_date || options.modified_by.is_some() {
        let parts = ooxml_opc::unzip_parts_where(
            &source.bytes(),
            ooxml_opc::MAX_TOTAL_UNCOMPRESSED_BYTES,
            |part| part == CORE_PROPERTIES_PART,
        )
        .map_err(SessionSaveError::Write)?;
        let core = &parts[core_properties_index(&parts)?].1;
        core_stamp_source(core, options)?;
    }
    Ok(())
}

fn save_stamp(
    source: &[u8],
    options: &SessionSaveOptions,
) -> Result<SessionSave, SessionSaveError> {
    let mut parts = ooxml_opc::unzip_parts(source).map_err(SessionSaveError::Write)?;
    let core_index = core_properties_index(&parts)?;
    let core = &mut parts[core_index].1;
    let updated = update_core_properties(
        core_stamp_source(core, options)?,
        options.update_modified_date,
        options.modified_by.as_deref(),
        &options.now,
    );
    verify_core_stamp(updated.as_bytes(), options)?;
    let mut report = SessionSaveReport::default();
    let bytes = if updated.as_bytes() == core.as_slice() {
        source.to_vec()
    } else {
        *core = updated.into_bytes();
        report.changed_parts.push(CORE_PROPERTIES_PART.to_owned());
        ooxml_opc::rezip_parts_preserving(&parts, source).map_err(SessionSaveError::Write)?
    };
    Ok(SessionSave { bytes, report })
}

#[cfg(test)]
thread_local! {
    static SOURCE_PART_READS: std::cell::Cell<usize> = const { std::cell::Cell::new(0) };
    static INLINE_PROJECTIONS: std::cell::Cell<usize> = const { std::cell::Cell::new(0) };
    static INLINE_RESEEDS: std::cell::Cell<usize> = const { std::cell::Cell::new(0) };
    static INLINE_REOPENS: std::cell::Cell<usize> = const { std::cell::Cell::new(0) };
    static INLINE_SPAN_BYTES: std::cell::Cell<usize> = const { std::cell::Cell::new(0) };
}

const MAX_INLINE_TEXT_SITES: usize = 2;

struct InlineInsertion {
    from: u32,
    text: String,
}

impl InlineInsertion {
    fn recorded(
        doc: &EditingDoc,
        paragraph: usize,
        proof: &crate::provenance::Proof,
        kind: &str,
    ) -> Option<(Self, crate::segments::SegmentIndex)> {
        let [edit] = proof.edits.as_slice() else {
            return None;
        };
        let txn = doc.yrs_doc().transact();
        let story = crate::story_text(&txn, BODY_STORY)?;
        let (mut body, _) = crate::segments::build_indexes(&story, &txn);
        let (mark, unit) = body.segment_units()?.get(paragraph)?.split_last()?;
        if !matches!(&mark.0, Out::YMap(map) if crate::is_pilcrow(map, &txn)) {
            return None;
        }
        let mut offset = 0u32;
        let mut host = None;
        let mut atom = false;
        for (value, _) in unit {
            let next = offset.checked_add(crate::out_len(value))?;
            match value {
                Out::Any(Any::String(text)) => {
                    if offset <= edit.live_from
                        && edit.live_to <= next
                        && (offset < edit.live_from || edit.live_to < next)
                    {
                        host = Some((offset, text));
                    }
                }
                Out::YMap(map) if !atom => {
                    if crate::map_string(map, &txn, crate::KIND_KEY)? != kind {
                        return None;
                    }
                    atom = true;
                }
                _ => return None,
            }
            offset = next;
        }
        if !atom || edit.from != edit.live_from || offset != proof.live_width {
            return None;
        }
        let (base, live) = host?;
        let start = crate::segments::utf16_byte_offset(live, edit.live_from - base)?;
        let end = crate::segments::utf16_byte_offset(live, edit.live_to - base)?;
        let text = live.get(start..end)?.to_owned();
        if text.is_empty()
            || text.chars().any(|ch| {
                ch.is_control()
                    || matches!(
                        ch,
                        '\u{ad}' | '\u{2011}' | '\u{f000}'..='\u{f8ff}' | '\u{fffe}' | '\u{ffff}'
                    )
            })
        {
            return None;
        }
        if !body.splice_indexed_unit(paragraph, 0, edit.live_from, edit.live_to, "", None) {
            return None;
        }
        Some((
            Self {
                from: edit.from,
                text,
            },
            body,
        ))
    }

    fn verify_seed(
        body: &crate::segments::SegmentIndex,
        txn: &impl ReadTxn,
        index: &SourceIndex,
    ) -> Option<()> {
        #[cfg(test)]
        INLINE_RESEEDS.set(INLINE_RESEEDS.get() + 1);
        let seed = EditingDoc::new(0);
        let bytes = index.bytes();
        index
            .as_opened(|| crate::seed::seed_stories_with_limits(&seed, &bytes, &index.parse_limits))
            .ok()?;
        let baseline = seed.yrs_doc().transact();
        let story = crate::story_text(&baseline, BODY_STORY)?;
        let mut expected = story.diff(&baseline, YChange::identity).into_iter();
        for (value, attrs) in body.segment_units()?.iter().flat_map(|unit| unit.iter()) {
            let segment = expected.next()?;
            if *attrs != segment.attributes {
                return None;
            }
            match (value, segment.insert) {
                (Out::Any(text), Out::Any(original)) if *text == original => {}
                (Out::YMap(map), Out::YMap(original)) => {
                    if map.len(txn) != original.len(&baseline)
                        || !map.iter(txn).all(|(key, value)| {
                            matches!(value, Out::Any(_))
                                && original.get(&baseline, key) == Some(value)
                        })
                    {
                        return None;
                    }
                }
                _ => return None,
            }
        }
        expected.next().is_none().then_some(())
    }

    fn save(
        index: &SourceIndex,
        ordinal: u32,
        kind: &str,
        projected: S9PackageWire,
        candidates: impl Iterator<Item = String>,
    ) -> Option<SessionSave> {
        let path = index.body_part_path()?;
        let source = index.bytes();
        let mut parts = ooxml_opc::unzip_parts(&source).ok()?;
        let position = parts.iter().position(|(name, _)| name == path)?;
        for saved in candidates {
            parts[position].1 = saved.into_bytes();
            let bytes = ooxml_opc::rezip_parts_preserving(&parts, &source).ok()?;
            #[cfg(test)]
            INLINE_REOPENS.set(INLINE_REOPENS.get() + 1);
            let (mut reopened, saved_parts) = index
                .as_opened(|| {
                    crate::seed::parse_docx_package_with_digest_and_limits(
                        &bytes,
                        index.package_digest().to_owned(),
                        &index.parse_limits,
                    )
                })
                .ok()?;
            normalize_inline_runs(&mut reopened.document.package, ordinal, kind)?;
            if reopened.document.package == projected && saved_parts == parts {
                return Some(SessionSave {
                    bytes,
                    report: SessionSaveReport {
                        changed_parts: vec![path.to_owned()],
                        ..SessionSaveReport::default()
                    },
                });
            }
        }
        None
    }

    fn candidates<'a>(
        &self,
        original: &'a str,
        ordinal: u32,
        kind: &str,
    ) -> Option<impl Iterator<Item = String> + 'a> {
        let start = paragraph_occurrences(original)?
            .get(ordinal as usize)?
            .tag
            .start;
        let rest = original.get(start..)?;
        let paragraph = rest.get(element_span(rest, &[])?)?;
        let mut sites = self.text_sites(paragraph, kind)?;
        let escaped = self.escaped();
        let bytes = original.as_bytes();
        sites.retain(|&site| {
            let at = start + site;
            let window = [
                &bytes[at.saturating_sub(2)..at],
                escaped.as_bytes(),
                &bytes[at..(at + 2).min(bytes.len())],
            ]
            .concat();
            !window.windows(3).any(|bytes| bytes == b"]]>")
        });
        if sites.is_empty() {
            return None;
        }
        Some(sites.into_iter().map(move |site| {
            let at = start + site;
            let mut saved = String::with_capacity(original.len() + escaped.len());
            saved.push_str(&original[..at]);
            saved.push_str(&escaped);
            saved.push_str(&original[at..]);
            saved
        }))
    }

    fn escaped(&self) -> String {
        self.text
            .replace('&', "&amp;")
            .replace('<', "&lt;")
            .replace('>', "&gt;")
    }

    fn text_sites(&self, paragraph: &str, kind: &str) -> Option<Vec<usize>> {
        let limits = ParseLimits::default();
        let xml = parse_xml(paragraph.as_bytes(), "", &mut ParseBudget::new(&limits)).ok()?;
        let root = xml.root()?;
        let mut pending = vec![root];
        let mut control = false;
        while let Some(node) = pending.pop() {
            if node.local_name() == "sdt" {
                if kind != "sdt" || control {
                    return None;
                }
                control = true;
            }
            if matches!(
                node.local_name(),
                "permStart"
                    | "permEnd"
                    | "bookmarkStart"
                    | "bookmarkEnd"
                    | "commentRangeStart"
                    | "commentRangeEnd"
                    | "AlternateContent"
                    | "sdtEndPr"
                    | "lock"
                    | "dataBinding"
                    | "anchor"
                    | "rPrChange"
            ) {
                return None;
            }
            pending.extend(node.child_elements());
        }
        let mut offset = 0u32;
        let mut atoms = 0;
        let mut sites = Vec::new();
        let mut touched_properties = None;
        let mut touch = |properties| {
            if touched_properties.is_some_and(|previous| previous != properties) {
                return None;
            }
            touched_properties = Some(properties);
            Some(())
        };
        let mut cursor = start_tag_end(paragraph)?;
        for (i, child) in root.child_elements().enumerate() {
            let range = next_child_span(paragraph, &mut cursor)?;
            let raw_child = paragraph.get(range.clone())?;
            match child.name.as_str() {
                "w:pPr" if i == 0 => continue,
                "w:sdt" if kind == "sdt" => {
                    atoms += 1;
                    let base = offset;
                    offset = offset.checked_add(1)?;
                    if (base..=offset).contains(&self.from) {
                        touch(control_run_properties(raw_child, child)?)?;
                    }
                    continue;
                }
                "w:r" => {}
                _ => return None,
            }
            let mut touched = false;
            for (j, item) in child.child_elements().enumerate() {
                match item.name.as_str() {
                    "w:rPr" if j == 0 => continue,
                    "w:drawing"
                        if kind == "image" && item.child_by_full_name("wp:inline").is_some() =>
                    {
                        if atoms != 0 || child.child_by_full_name("w:t").is_some() {
                            return None;
                        }
                        atoms += 1;
                        let base = offset;
                        offset = offset.checked_add(1)?;
                        touched |= (base..=offset).contains(&self.from);
                        continue;
                    }
                    "w:t" if item.children.iter().all(|n| matches!(n, XmlNode::Text(_))) => {}
                    _ => return None,
                }
                let mut text = item.text_content();
                if text.contains(['\r', '\n']) {
                    return None;
                }
                let base = offset;
                offset = offset.checked_add(crate::ops::utf16_len(&text))?;
                if !(base..=offset).contains(&self.from) {
                    continue;
                }
                touched = true;
                if text.is_empty() {
                    continue;
                }
                let byte = crate::segments::utf16_byte_offset(&text, self.from - base)?;
                text.insert_str(byte, &self.text);
                if (text.starts_with(' ') || text.ends_with(' '))
                    && item.attributes.get("xml:space").map(String::as_str) != Some("preserve")
                {
                    continue;
                }
                let span = element_span(raw_child, &[j as u32])?;
                let raw = raw_child.get(span.clone())?;
                sites.push(range.start + span.start + text_byte(raw, &text[..byte])?);
            }
            if touched {
                let properties = if child.child_by_full_name("w:rPr").is_some() {
                    raw_child.get(element_span(raw_child, &[0])?)?
                } else {
                    ""
                };
                touch(properties)?;
            }
        }
        debug_assert!(sites.len() <= MAX_INLINE_TEXT_SITES);
        (atoms == 1).then_some(sites)
    }
}

fn element_span(xml: &str, path: &[u32]) -> Option<std::ops::Range<usize>> {
    let span = s13::element_span(xml, path)?;
    #[cfg(test)]
    INLINE_SPAN_BYTES.set(INLINE_SPAN_BYTES.get() + span.end);
    Some(span)
}

fn next_child_span(paragraph: &str, cursor: &mut usize) -> Option<std::ops::Range<usize>> {
    let span = element_span(paragraph.get(*cursor..)?, &[])?;
    let start = *cursor + span.start;
    *cursor += span.end;
    Some(start..*cursor)
}

fn control_run_properties<'a>(raw: &'a str, control: &XmlElement) -> Option<&'a str> {
    let mut contents = control
        .child_elements()
        .enumerate()
        .filter(|(_, child)| child.name == "w:sdtContent");
    let (i, content) = contents.next()?;
    let mut runs = content.child_elements();
    let run = runs.next()?;
    if contents.next().is_some() || run.name != "w:r" || runs.next().is_some() {
        return None;
    }
    let mut properties = run
        .child_elements()
        .enumerate()
        .filter(|(_, child)| child.name == "w:rPr");
    let Some((j, _)) = properties.next() else {
        return Some("");
    };
    if properties.next().is_some() {
        return None;
    }
    raw.get(element_span(raw, &[i as u32, 0, j as u32])?)
}

fn start_tag_end(element: &str) -> Option<usize> {
    let mut quote = None;
    let end = element.find(|ch| match quote {
        Some(open) => {
            if ch == open {
                quote = None;
            }
            false
        }
        None if matches!(ch, '\'' | '"') => {
            quote = Some(ch);
            false
        }
        None => ch == '>',
    })?;
    Some(end + 1)
}

fn text_byte(element: &str, prefix: &str) -> Option<usize> {
    let mut raw = element.get(start_tag_end(element)?..)?;
    if raw.split_once('<')?.1 != "/w:t>" {
        return None;
    }
    for ch in prefix.chars() {
        raw = if raw.starts_with('&') {
            raw.split_once(';')?.1
        } else {
            raw.strip_prefix(ch)?
        };
    }
    Some(element.len() - raw.len())
}

fn normalize_inline_runs(package: &mut S9PackageWire, ordinal: u32, kind: &str) -> Option<()> {
    let paragraph = package.document.content.iter_mut().find_map(|block| {
        let BlockContent::Paragraph(p) = block else {
            return None;
        };
        (p.source_ordinal == Some(ordinal)).then(|| Arc::make_mut(p))
    })?;
    let mut atoms = 0;
    for mut item in std::mem::take(&mut paragraph.content) {
        match &mut item {
            ParagraphContent::Inline(InlineNode::InlineSdt(control)) if kind == "sdt" => {
                let props = &control.properties;
                if props.sdt_type != "plainText"
                    || props.lock.is_some()
                    || props.data_binding.is_some()
                    || props.raw_properties_xml.is_none()
                    || props.raw_end_properties_xml.is_some()
                    || !control.content.iter().all(|node| {
                        matches!(node, InlineNode::Run(run) if run.property_changes.is_none()
                            && run.content.iter().all(|c| matches!(c, RunContent::Text { .. })))
                    })
                {
                    return None;
                }
                atoms += 1;
            }
            ParagraphContent::Inline(InlineNode::Run(run))
                if run.property_changes.is_none() && run.direction_scopes.is_empty() =>
            {
                if let [RunContent::Drawing { image, .. }] = run.content.as_slice()
                    && kind == "image"
                    && image.wrap.wrap_type == "inline"
                {
                    atoms += 1;
                } else {
                    let mut text = String::new();
                    for part in &run.content {
                        let RunContent::Text { text: value, .. } = part else {
                            return None;
                        };
                        text.push_str(value);
                    }
                    if let Some(ParagraphContent::Inline(InlineNode::Run(last))) =
                        paragraph.content.last_mut()
                        && last.formatting == run.formatting
                        && let [RunContent::Text { text: previous, .. }] =
                            last.content.as_mut_slice()
                    {
                        previous.push_str(&text);
                        continue;
                    }
                    run.content = vec![RunContent::Text {
                        text,
                        preserve_space: None,
                    }];
                }
            }
            _ => return None,
        }
        paragraph.content.push(item);
    }
    (atoms == 1).then_some(())
}

/// The body paragraphs a save writes from the projection rather than as source bytes.
#[derive(Default)]
struct WrittenParagraphs {
    spliced: bool,
    seeded: BTreeMap<String, u32>,
    changed: BTreeSet<String>,
    /// Those that took over a field of a removed one, see [`TAKEN_OVER`].
    taken_over: BTreeSet<String>,
    property_children: BTreeMap<u32, u32>,
    plain_text: BTreeMap<String, (u32, bool)>,
    /// The paragraphs whose checkboxes are set in place, each with its ordinal and the new
    /// payloads of its controls, `None` for one that stays as it is.
    boxes: BTreeMap<String, (u32, Vec<Option<Attrs>>)>,
    later_comments: bool,
    /// What the write of a paragraph has to keep of its source, and the refusal where it does not.
    keeps: BTreeMap<u32, (Keeps, Unsupported)>,
    inserted: Vec<SpliceAnchor>,
    removed: BTreeSet<u32>,
}

#[derive(Clone)]
enum Keeps {
    /// Every byte but one stretch of text.
    AllButText,
    /// Everything, once its suggestions are rejected or as [`Self::AllButText`], beside the letters
    /// the session has.
    AllButSuggestions(String),
}

impl WrittenParagraphs {
    fn writes(&self, key: &str) -> bool {
        self.changed.contains(key) || (self.spliced && !self.seeded.contains_key(key))
    }
}

fn text_before_comments(
    plan: &ParagraphSavePlan,
    body_part: &str,
    keys: &BTreeSet<String>,
) -> bool {
    let Some(part) = plan.spliced_parts.iter().find(|p| p.part == body_part) else {
        return false;
    };
    let [patch] = part.paragraph_patches.as_slice() else {
        return false;
    };
    let supported = match patch.seed.units.as_slice() {
        [
            UnitV1::Atom { atom_kind: a, .. },
            UnitV1::Text { text, .. },
            UnitV1::Atom { atom_kind: b, .. },
        ] if a == "field" && b == "field" => {
            let end = text.encode_utf16().count();
            patch
                .text_edits
                .iter()
                .all(|edit| edit.from > 1 && edit.to as usize <= end)
        }
        units => !units.is_empty() && units.iter().all(|u| matches!(u, UnitV1::Text { .. })),
    };
    supported
        && keys.contains(&patch.session_key)
        && part.changed.as_slice() == [patch.ordinal]
        && part.inserted.is_empty()
        && part.removed.is_empty()
        && part.legacy_paragraphs.is_empty()
        && part.table_patches.is_empty()
        && types_plain_text(patch)
}

/// Whether the patch changes nothing but the text at one place, typed like the text beside it.
fn types_plain_text(patch: &ParagraphPatchV1) -> bool {
    let units = &patch.seed.units;
    let [edit] = patch.text_edits.as_slice() else {
        return false;
    };
    let attrs_at = |at: u32| {
        let mut end = 0;
        for unit in units {
            let (attrs, length) = match unit {
                UnitV1::Text { text, attrs } => (Some(attrs), utf16_len(text)),
                UnitV1::Atom { .. } => (None, 1),
            };
            end += length;
            if at < end {
                return attrs;
            }
        }
        None
    };
    let beside = [edit.from.checked_sub(1), Some(edit.from), Some(edit.to)];
    let mark = patch.seed.properties.get("defaultTextFormatting");
    let plain = |text: &InsertedTextV1| {
        if units.is_empty() {
            typed_as_inherited(text, mark)
        } else {
            (beside.iter().flatten()).any(|at| attrs_at(*at) == Some(&text.attrs))
        }
    };
    patch.para_deltas.is_empty() && patch.run_edits.is_empty() && edit.insert.iter().all(plain)
}

/// Whether `written` is the paragraph `source` with one stretch of text put in, taken out or
/// replaced. New text may stand in runs of its own, also between the halves of a run.
fn changes_one_text(source: &str, written: &str) -> bool {
    if !keeps_spaces(source, written) {
        return false;
    }
    let [source, written] =
        [source, written].map(|xml| xml.replace(r#"<w:t xml:space="preserve">"#, "<w:t>"));
    let mut start = (source.char_indices().zip(written.chars()))
        .find(|((_, old), new)| old != new)
        .map_or(source.len().min(written.len()), |((at, _), _)| at);
    if let Some(tag) = source[..start].rfind('<')
        && !source[tag..start].contains('>')
    {
        start = tag;
    }
    let (before, old) = source.split_at(start);
    let new = &written[start..];
    let end: usize = (old.chars().rev().zip(new.chars().rev()))
        .take_while(|(old, new)| old == new)
        .map(|(old, _)| old.len_utf8())
        .sum();
    let (gone, put) = (&old[..old.len() - end], &new[..new.len() - end]);
    let in_text = (before.rsplit_once('<')).is_some_and(|(_, tag)| tag.starts_with("w:t>"));
    if gone.contains('<') || !in_text && !(gone.is_empty() && put.contains('<')) {
        return false;
    }
    let (run, beside) = around(&source, start);
    // The session does not see how a run without text is formatted.
    let empty = before.ends_with("<w:t>") && old.starts_with("</w:t>");
    if !put.contains('<') {
        return run.is_some_and(|run| !empty || look(&source, run).is_empty());
    }
    let Some(run) = run else {
        // Text in a paragraph without runs looks like its mark.
        let mark = || child(&source, child(&source, 0..source.len(), "w:pPr")?, "w:rPr");
        let runs = ["<w:r>", "<w:r "].iter().any(|run| source.contains(run));
        let beside = if runs {
            beside
        } else {
            [mark().map(|mark| &source[mark]), None]
        };
        return plain_runs(put, &beside);
    };
    let (opened, own) = (&source[run.start..start], look(&source, run.clone()));
    // The run after the new ones starts with the same bytes as the first of them.
    if let Some(runs) = put.strip_suffix(opened) {
        return plain_runs(&format!("{opened}{runs}"), &around(&source, run.start).1);
    }
    (put.strip_prefix("</w:t></w:r>"))
        .and_then(|put| put.strip_suffix("<w:t>")?.strip_suffix(own))
        .and_then(|put| Some(&put[..put.rfind("<w:r").filter(|at| put[*at..].ends_with('>'))?]))
        .is_some_and(|runs| plain_runs(runs, &[(!empty).then_some(own)]))
}

/// The innermost run of the paragraph `xml` around `at`, and what the runs look like whose text
/// ends and begins there.
fn around(xml: &str, at: usize) -> (Option<Range<usize>>, [Option<&str>; 2]) {
    let (mut run, mut holder) = (None, 0..xml.len());
    loop {
        let (mut beside, mut inner) = ([None, None], None);
        for span in children(xml, holder) {
            if span.start < at && at < span.end {
                inner = Some(span);
            } else if (span.end == at || span.start == at) && named(xml, &span, "w:r") {
                let mut held = children(xml, span.clone());
                let first = held.find(|held| !named(xml, held, "w:rPr"));
                let behind = span.start == at;
                let text = if behind { first } else { held.last().or(first) };
                beside[usize::from(behind)] = text
                    .filter(|text| has_text(xml, text))
                    .map(|_| look(xml, span));
            }
        }
        let Some(span) = inner else {
            return (run, beside);
        };
        if named(xml, &span, "w:r") {
            run = Some(span.clone());
        }
        holder = span;
    }
}

/// The `w:rPr` of the run `run` in `xml`, empty where that says nothing.
fn look(xml: &str, run: Range<usize>) -> &str {
    let look = child(xml, run, "w:rPr");
    let look = look.filter(|look| children(xml, look.clone()).next().is_some());
    look.map_or("", |look| &xml[look])
}

fn has_text(xml: &str, element: &Range<usize>) -> bool {
    named(xml, element, "w:t") && content(xml, element).is_some_and(|text| !text.is_empty())
}

fn named(xml: &str, element: &Range<usize>, name: &str) -> bool {
    let tag = xml[element.clone()].strip_prefix('<');
    let rest = tag.and_then(|tag| tag.strip_prefix(name));
    rest.is_some_and(|rest| rest.starts_with(['>', '/', ' ', '\t', '\r', '\n']))
}

fn child(xml: &str, element: Range<usize>, name: &str) -> Option<Range<usize>> {
    children(xml, element).find(|child| named(xml, child, name))
}

/// The elements directly in `element` of `xml`, in order.
fn children(xml: &str, element: Range<usize>) -> impl Iterator<Item = Range<usize>> {
    let content = content(xml, &element).unwrap_or(0..0);
    let mut cursor = content.start;
    std::iter::from_fn(move || next_child_span(&xml[..content.end], &mut cursor))
}

/// What stands between the tags of `element` in `xml`, `None` where that is a single tag.
fn content(xml: &str, element: &Range<usize>) -> Option<Range<usize>> {
    let mut quote = None;
    let tag = xml[element.clone()].find(|char| match quote {
        Some(open) => {
            quote = quote.filter(|_| char != open);
            false
        }
        None if matches!(char, '"' | '\'') => {
            quote = Some(char);
            false
        }
        None => char == '>',
    })?;
    let start = element.start + tag + 1;
    let end = start + xml[start..element.end].rfind("</")?;
    (!xml[..start].ends_with("/>")).then_some(start..end)
}

/// Whether the texts of the paragraph `written` that begin or end with a space and do not say so are
/// those of `source`. Word drops such a space, and shows it once the text says so.
fn keeps_spaces(source: &str, written: &str) -> bool {
    let space = |reference: &str| {
        let code = reference.strip_prefix('#').and_then(|code| {
            let hex = code
                .strip_prefix('x')
                .map(|hex| u32::from_str_radix(hex, 16));
            hex.unwrap_or_else(|| code.parse()).ok()
        });
        matches!(code, Some(9 | 10 | 13 | 32))
    };
    let hides = |text: &str| {
        let first = (text.strip_prefix('&')).and_then(|text| text.split_once(';'));
        let last = (text.strip_suffix(';')).and_then(|text| text.rsplit_once('&'));
        text.trim_matches([' ', '\t', '\r', '\n']) != text
            || first.is_some_and(|(first, _)| space(first))
            || last.is_some_and(|(_, last)| space(last))
    };
    let unmarked = |xml| {
        let texts = str::split(xml, '<').filter_map(|part| {
            let rest = (part.strip_prefix("w:t")).or_else(|| part.strip_prefix("w:delText"))?;
            let (attributes, text) = rest.split_once('>')?;
            let named = attributes.is_empty() || attributes.starts_with(' ');
            (named && attributes != r#" xml:space="preserve""#).then_some(text)
        });
        texts.filter(move |text| hides(text))
    };
    unmarked(source).eq(unmarked(written))
}

/// Whether `xml` is runs that hold nothing but text and properties, which are none or those in
/// `beside`: others are what a writer left of them that the session does not know.
fn plain_runs(xml: &str, beside: &[Option<&str>]) -> bool {
    let known = |held: &str| {
        let written = |xml: &str| xml.replace(" />", "/>");
        (beside.iter().flatten()).any(|look| written(look) == written(held))
    };
    let plain = |run: Range<usize>| {
        let mut cursor = content(xml, &run).map(|content| content.start);
        let held = children(xml, run.clone()).enumerate().all(|(at, held)| {
            let whole = cursor.replace(held.end) == Some(held.start);
            let look = at == 0 && named(xml, &held, "w:rPr") && known(&xml[held.clone()]);
            whole && (look || xml[held].starts_with("<w:t>"))
        });
        held && named(xml, &run, "w:r") && cursor == content(xml, &run).map(|content| content.end)
    };
    let mut cursor = 0;
    while cursor < xml.len() {
        let start = cursor;
        let run = next_child_span(xml, &mut cursor).filter(|run| run.start == start);
        if !run.is_some_and(plain) {
            return false;
        }
    }
    true
}

/// Whether `written` is the paragraph `source` with suggestions, so that rejecting them gives back
/// every letter with its formatting and every other tag, in order. Not for a source with
/// suggestions of its own.
fn rejects_to_source(source: &str, written: &str) -> bool {
    let suggests = |xml: &str| {
        ["<w:ins ", "<w:del ", "<w:move"]
            .iter()
            .any(|tag| xml.contains(tag))
    };
    let held = without_insertions(source);
    !suggests(source)
        && keeps_spaces(source, written)
        && held.is_some()
        && held == without_insertions(written)
}

/// The letters of a paragraph and its tags, each with the properties of the run it stands in, but
/// for runs, their text and suggested deletions as such. Suggested insertions are left out.
fn without_insertions(xml: &str) -> Option<Vec<(&str, &str)>> {
    let mut held = Vec::new();
    let (mut in_run, mut inserted, mut properties) = (false, false, "");
    let mut rest = xml;
    while let Some(at) = rest.find('<') {
        let (text, tagged) = rest.split_at(at);
        let mut end = tagged.find('>')? + 1;
        let tag = &tagged[..end];
        if !inserted {
            let letters = text
                .char_indices()
                .map(|(at, c)| &text[at..at + c.len_utf8()]);
            held.extend(letters.map(|letter| (letter, properties)));
        }
        match tag[1..tag.len() - 1].split([' ', '/']).next()? {
            "w:ins" if !tag.ends_with("/>") => inserted = true,
            "w:r" => (in_run, properties) = (!tag.ends_with("/>"), ""),
            "w:rPr" if in_run && !tag.ends_with("/>") => {
                end = tagged.find("</w:rPr>")? + "</w:rPr>".len();
                properties = &tagged[..end];
            }
            "w:del" | "w:t" | "w:delText" => {}
            "" if tag == "</w:ins>" => inserted = false,
            "" if tag == "</w:r>" => (in_run, properties) = (false, ""),
            "" if matches!(tag, "</w:del>" | "</w:t>" | "</w:delText>") => {}
            _ if !inserted => held.push((tag, properties)),
            _ if in_run => {}
            _ => return None,
        }
        rest = &tagged[end..];
    }
    Some(held)
}

/// Whether the text of the paragraph `xml`, suggested deletions included, has the letters of `text`
/// in order. Tabs, breaks and special hyphens may be tags in one and characters in the other.
fn holds_letters(xml: &str, text: &str) -> bool {
    let letter = |c: &char| !c.is_control() && !matches!(c, '\u{ad}' | '\u{2011}');
    let mut held = String::new();
    for part in xml.split('<').skip(1) {
        if let Some((tag, content)) = part.split_once('>')
            && matches!(tag.split(' ').next(), Some("w:t" | "w:delText"))
        {
            held.push_str(content);
        }
    }
    // Any other reference stays as it is, and the paragraph is refused.
    for (reference, character) in [
        ("&lt;", "<"),
        ("&gt;", ">"),
        ("&quot;", "\""),
        ("&apos;", "'"),
        ("&amp;", "&"),
    ] {
        held = held.replace(reference, character);
    }
    held.chars().filter(letter).eq(text.chars().filter(letter))
}

fn written_body_paragraphs(
    plan: &ParagraphSavePlan,
    body_part: &str,
    retain_plain_text_edits: bool,
) -> Result<WrittenParagraphs, Unsupported> {
    if let Some(part) = plan.whole_parts.first() {
        return Err(if part.part == body_part {
            Unsupported::WholePart {
                part: part.part.clone(),
            }
        } else {
            Unsupported::Part {
                part: part.part.clone(),
            }
        });
    }
    let spliced: BTreeSet<&str> = plan
        .spliced_parts
        .iter()
        .map(|part| part.part.as_str())
        .collect();
    if let Some((part, _)) = plan
        .touched_parts
        .iter()
        .find(|(part, _)| !spliced.contains(part.as_str()))
    {
        return Err(if part == body_part {
            Unsupported::WholePart { part: part.clone() }
        } else {
            Unsupported::Part { part: part.clone() }
        });
    }
    let mut written = WrittenParagraphs::default();
    let mut planned = plan.patched_parts.iter().any(|(part, _)| part == body_part);
    for part in &plan.spliced_parts {
        let edited = part.writes();
        if part.part != body_part {
            if edited {
                return Err(Unsupported::Part {
                    part: part.part.clone(),
                });
            }
            continue;
        }
        planned = true;
        written.spliced = true;
        if !part.section_only.is_empty() {
            return Err(Unsupported::Sections);
        }
        if !part.table_patches.is_empty() {
            return Err(Unsupported::NestedParagraph);
        }
        let changed: BTreeSet<u32> = part.changed.iter().copied().collect();
        for patch in &part.paragraph_patches {
            if !cfg!(target_family = "wasm")
                && let Some(boxes) = set_boxes(patch)
            {
                let boxes = (patch.ordinal, boxes);
                written.boxes.insert(patch.session_key.clone(), boxes);
            }
        }
        if retain_plain_text_edits {
            for patch in &part.paragraph_patches {
                let attrs = patch.seed.units.first().and_then(|unit| match unit {
                    UnitV1::Text { attrs, .. } => Some(attrs),
                    UnitV1::Atom { .. } => None,
                });
                let mut inherited = false;
                if patch.front.is_none()
                    && patch.run_edits.is_empty()
                    && patch.para_deltas.is_empty()
                    && !patch.text_edits.is_empty()
                    && (patch.seed.units.len() <= 1)
                    && (patch.seed.units.is_empty() || attrs.is_some())
                    && patch
                        .text_edits
                        .iter()
                        .flat_map(|edit| &edit.insert)
                        .all(|text| {
                            attrs.map_or_else(
                                || {
                                    inherited |= !text.attrs.is_empty();
                                    text.attrs.is_empty()
                                        || typed_as_inherited(
                                            text,
                                            patch.seed.properties.get("defaultTextFormatting"),
                                        )
                                },
                                |attrs| attrs == &text.attrs,
                            )
                        })
                {
                    written
                        .plain_text
                        .insert(patch.session_key.clone(), (patch.ordinal, inherited));
                }
            }
        }
        let taken_over = part.legacy_paragraphs.iter();
        let taken_over = taken_over.filter(|legacy| legacy.detail.contains(TAKEN_OVER));
        let taken_over: BTreeSet<u32> = taken_over.map(|legacy| legacy.ordinal).collect();
        for (ordinal, key) in &part.paragraphs {
            written.seeded.insert(key.clone(), *ordinal);
            if changed.contains(ordinal) {
                written.changed.insert(key.clone());
            }
            if taken_over.contains(ordinal) {
                written.taken_over.insert(key.clone());
            }
        }
        written.inserted.extend(&part.inserted);
        written.removed.extend(&part.removed);
    }
    if !planned {
        return Err(Unsupported::WholePart {
            part: body_part.to_owned(),
        });
    }
    Ok(written)
}

/// Whether typed text carries exactly the formatting it inherits, ignoring a complex-script twin
/// that only the style sets: neither the text nor its paragraph mark names it.
fn typed_as_inherited(text: &InsertedTextV1, mark: Option<&serde_json::Value>) -> bool {
    if let Some(mark) = mark.and_then(serde_json::Value::as_object)
        && mark.keys().any(|key| !text.attrs.contains_key(key))
    {
        return false;
    }
    let inherited = |key: &String| {
        matches!(key.as_str(), "boldCs" | "italicCs") && !text.attrs.contains_key(key)
    };
    text.inherit.keys().filter(|key| !inherited(key)).count() == text.attrs.len()
        && text
            .attrs
            .iter()
            .all(|(key, value)| text.inherit.get(key) == Some(value))
}

/// The new payloads of the controls in a paragraph whose checkboxes `patch` sets, `None` for a
/// control that stays as it is.
fn set_boxes(patch: &ParagraphPatchV1) -> Option<Vec<Option<Attrs>>> {
    let mut shown = patch.control_text.as_ref()?.chars();
    let (mut boxes, mut checkbox) = (Vec::new(), false);
    for unit in &patch.seed.units {
        let UnitV1::Atom {
            atom_kind, payload, ..
        } = unit
        else {
            continue;
        };
        if atom_kind != "sdt" {
            continue;
        }
        let mut set = None;
        if is_checkbox(payload) {
            checkbox = true;
            set = Some(checkbox_showing(payload, shown.next()?)?).filter(|next| next != payload);
        }
        boxes.push(set);
    }
    checkbox.then_some(boxes)
}

/// Gives the paragraphs with `boxes` the content of their source with those boxes set, but for
/// those in a control that locks its content or takes it from data. The ordinals of the set ones.
fn set_model_boxes(
    blocks: &mut [BlockContent],
    source: &[BlockContent],
    boxes: &BTreeMap<String, (u32, Vec<Option<Attrs>>)>,
) -> BTreeSet<u32> {
    let mut set = BTreeSet::new();
    let of =
        |ordinal| (boxes.values()).find_map(|(at, boxes)| (Some(*at) == ordinal).then_some(boxes));
    for block in blocks {
        match block {
            _ if boxes.is_empty() => break,
            BlockContent::Paragraph(paragraph) => {
                let Some(boxes) = of(paragraph.source_ordinal) else {
                    continue;
                };
                set.extend(paragraph.source_ordinal);
                let paragraph = Arc::make_mut(paragraph);
                let source = (paragraph.source_ordinal).and_then(|at| source_paragraph(source, at));
                if let Some(source) = source {
                    let para_id = paragraph.para_id.take();
                    *paragraph = (**source).clone();
                    paragraph.para_id = para_id;
                }
                let controls = paragraph.content.iter_mut().filter_map(|item| match item {
                    ParagraphContent::Inline(InlineNode::InlineSdt(control)) => Some(control),
                    _ => None,
                });
                for (control, payload) in controls.zip(boxes) {
                    if let Some(payload) = payload {
                        set_model_box(control, payload);
                    }
                }
            }
            BlockContent::Table(table) => {
                for row in &mut Arc::make_mut(table).rows {
                    for cell in &mut row.cells {
                        set.extend(set_model_boxes(&mut cell.content, source, boxes));
                    }
                }
            }
            // The lock of a group is for what stands around its controls.
            BlockContent::BlockSdt(control)
                if control.properties.data_binding.is_none()
                    && (control.properties.sdt_type == "group"
                        || !matches!(
                            control.properties.lock.as_deref(),
                            Some("contentLocked" | "sdtContentLocked")
                        )) =>
            {
                let content = &mut Arc::make_mut(control).content;
                set.extend(set_model_boxes(content, source, boxes));
            }
            BlockContent::BlockSdt(_) | BlockContent::RawXml(_) => {}
        }
    }
    set
}

fn set_model_box(control: &mut InlineSdt, payload: &Attrs) {
    let checked = payload["checked"].as_bool();
    control.properties.checked = checked;
    control.properties.raw_properties_xml = payload["rawPropertiesXml"].as_str().map(str::to_owned);
    if let Some(state) = &mut control.properties.control_state {
        state.checked = checked;
    }
    let state = if checked == Some(true) {
        &control.properties.checked_state
    } else {
        &control.properties.unchecked_state
    };
    let font = state.as_ref().and_then(|state| state.font.clone());
    let font = font.filter(|font| !font.is_empty());
    for item in &mut control.content {
        let InlineNode::Run(run) = item else {
            continue;
        };
        let [RunContent::Text { text, .. }] = run.content.as_mut_slice() else {
            continue;
        };
        *text = checkbox_glyph(payload).into_iter().collect();
        if font.is_some() {
            let formatting = run.formatting.get_or_insert_with(Default::default);
            let family = formatting.font_family.get_or_insert_with(Default::default);
            (family.ascii, family.ascii_theme) = (font.clone(), None);
            (family.h_ansi, family.h_ansi_theme) = (font.clone(), None);
            (family.east_asia, family.east_asia_theme) = (font.clone(), None);
        }
    }
}

/// `None` for a `paragraph` with two places a reader can tell apart and `seed`, what the session
/// holds of it, cannot: text typed at one could be saved at the other.
fn tells_places_apart(paragraph: &str, seed: &[UnitV1]) -> Option<()> {
    let mut length = 0;
    let ends = seed.iter().map(|unit| {
        length += match unit {
            UnitV1::Text { text, .. } => utf16_len(text),
            UnitV1::Atom { .. } => 1,
        };
        length
    });
    let mut places = Places {
        ends: ends.collect(),
        at: 0,
        last: None,
    };
    places.read(paragraph, 0..paragraph.len(), None)?;
    (places.at == length).then_some(())
}

struct Places<'x> {
    ends: BTreeSet<u32>,
    at: u32,
    /// What the text before `at` looks like, and the tag of the link it stands in.
    last: Option<(String, Option<&'x str>)>,
}

impl<'x> Places<'x> {
    fn read(&mut self, xml: &'x str, holder: Range<usize>, link: Option<&'x str>) -> Option<()> {
        for span in children(xml, holder) {
            let is = |names: &[&str]| names.iter().any(|name| named(xml, &span, name));
            if is(&["w:r"]) {
                let width = text_width(xml, &span)?;
                if width == 0 {
                    continue;
                }
                let place = (shown_look(xml, &span), link);
                let differs = self.last.as_ref().is_some_and(|last| *last != place);
                if differs && !self.ends.contains(&self.at) {
                    return None;
                }
                self.at += width;
                self.last = Some(place);
            } else if is(&["w:hyperlink"]) && link.is_none() {
                let tag = content(xml, &span).map_or(span.end, |held| held.start);
                let tag = &xml[span.start..tag];
                self.read(xml, span, Some(tag))?;
            } else if !is(&["w:pPr", "w:proofErr"])
                && (link.is_some() || !is(&["w:bookmarkStart", "w:bookmarkEnd"]))
            {
                return None;
            }
        }
        Some(())
    }
}

fn text_width(xml: &str, run: &Range<usize>) -> Option<u32> {
    children(xml, run.clone()).try_fold(0, |width, held| {
        let is = |name| named(xml, &held, name);
        if is("w:t") {
            let text = content(xml, &held).map_or("", |text| &xml[text]);
            let known = ["&amp;", "&lt;", "&gt;", "&quot;", "&apos;"];
            let text = (known.iter()).fold(text.to_owned(), |text, name| text.replace(name, "_"));
            return (!text.contains('&')).then(|| width + utf16_len(&text));
        }
        let one = ["w:tab", "w:br", "w:cr", "w:noBreakHyphen", "w:softHyphen"];
        let none = ["w:rPr", "w:lastRenderedPageBreak"];
        let wide = u32::from(one.into_iter().any(is));
        (wide == 1 || none.into_iter().any(is)).then_some(width + wide)
    })
}

/// The properties of a run that show, as its source has them.
fn shown_look(xml: &str, run: &Range<usize>) -> String {
    let look = child(xml, run.clone(), "w:rPr").into_iter();
    let quiet = ["w:noProof", "w:webHidden", "w:lang"];
    look.flat_map(|look| children(xml, look))
        .filter(|held| !quiet.iter().any(|name| named(xml, held, name)))
        .map(|held| &xml[held])
        .collect()
}

fn text_patch_markup(
    output: &mut ProjectionOutput,
    keys: &[String],
    written: &WrittenParagraphs,
    part: &SplicedPart,
    seeded: &BTreeSet<u32>,
    (source, xml): (&[BlockContent], &str),
) -> KeptMarkup {
    let occurrences = paragraph_occurrences(xml).unwrap_or_default();
    let apart = |patch: &ParagraphPatchV1| {
        let occurrence = occurrences.get(patch.ordinal as usize)?;
        let paragraph = &xml[occurrence.tag.start..];
        let paragraph = &paragraph[element_span(paragraph, &[])?];
        tells_places_apart(paragraph, &patch.seed.units)
    };
    let originals: BTreeSet<_> = source
        .iter()
        .filter_map(|block| match block {
            BlockContent::Paragraph(p) => p.source_ordinal,
            _ => None,
        })
        .collect();
    let mut patches: BTreeMap<_, _> = part
        .paragraph_patches
        .iter()
        .filter(|patch| {
            patch.control_text.is_none()
                && patch.front.is_none()
                && patch.run_edits.is_empty()
                && patch.para_deltas.is_empty()
                && !patch.text_edits.is_empty()
                && patch
                    .text_edits
                    .iter()
                    .flat_map(|edit| &edit.insert)
                    .all(|run| !run.attrs.contains_key("ins") && !run.attrs.contains_key("del"))
                && written.changed.contains(&patch.session_key)
                && written.seeded.get(&patch.session_key) == Some(&patch.ordinal)
                && seeded.contains(&patch.ordinal)
                && originals.contains(&patch.ordinal)
                && apart(patch).is_some()
        })
        .map(|patch| (patch.session_key.as_str(), (patch.ordinal, false)))
        .collect();
    let mut kept = Vec::new();
    output.deferred.retain(|entry| {
        if entry.story_id == BODY_STORY
            && !entry.block
            && matches!(
                (entry.family, entry.kind.as_str()),
                (ProjectionFamily::Fields, "hyperlink") | (ProjectionFamily::Markers, "bookmarks")
            )
            && let Some(paragraph) = entry.paragraph
            && let Some(key) = keys.get(paragraph)
            && let Some((ordinal, seen)) = patches.get_mut(key.as_str())
        {
            if !*seen {
                kept.push((
                    *ordinal,
                    Unsupported::Paragraph {
                        family: entry.family,
                        kind: entry.kind.clone(),
                        paragraph,
                    },
                ));
                *seen = true;
            }
            return false;
        }
        true
    });
    kept
}

fn bookmark_plan(plan: &ParagraphSavePlan, body: &str, ordinal: u32, key: &str) -> bool {
    let [(path, touched)] = plan.touched_parts.as_slice() else {
        return false;
    };
    if path != body
        || touched.as_slice() != [ordinal]
        || !plan.assignments.is_empty()
        || !plan.whole_parts.is_empty()
        || !plan.section_spliced_parts.is_empty()
        || plan.patched_parts.iter().any(|(_, ids)| !ids.is_empty())
    {
        return false;
    }
    let Some(part) = plan.spliced_parts.iter().find(|part| part.part == body) else {
        return false;
    };
    if part.changed != [ordinal]
        || !part.inserted.is_empty()
        || !part.removed.is_empty()
        || !part.section_only.is_empty()
        || !part.format_only.is_empty()
        || !part.table_patches.is_empty()
    {
        return false;
    }
    match (
        part.paragraph_patches.as_slice(),
        part.legacy_paragraphs.as_slice(),
    ) {
        ([patch], []) => {
            patch.ordinal == ordinal
                && patch.session_key == key
                && patch.run_edits.is_empty()
                && patch.para_deltas.is_empty()
                && patch.text_edits.len() == 1
        }
        ([], [marker]) => {
            marker.ordinal == ordinal
                && marker.code == PatchErrorCode::UnsupportedStructure
                && crate::paragraph_patch_plan::BOOKMARK_REFUSALS.contains(&marker.detail.as_str())
        }
        _ => false,
    }
}

fn bookmark_allocation<'a>(
    identities: &'a ParagraphIdentities,
    key: &str,
) -> Option<Option<&'a str>> {
    let mut allocated = None;
    for identity in &identities.paragraphs {
        if matches!(identity.id_origin, None | Some(ParagraphIdOrigin::Source)) {
            continue;
        }
        if allocated.is_some()
            || identity.id_origin != Some(ParagraphIdOrigin::Persisted)
            || !matches!(&identity.paragraph, ParagraphRef::Session { story, para_id }
                if story == BODY_STORY && para_id == key)
        {
            return None;
        }
        allocated = Some(identity.ooxml_para_id.as_deref()?);
    }
    Some(allocated)
}

fn source_paragraph(blocks: &[BlockContent], ordinal: u32) -> Option<&Arc<Paragraph>> {
    blocks.iter().find_map(|block| match block {
        BlockContent::Paragraph(p) if p.source_ordinal == Some(ordinal) => Some(p),
        _ => None,
    })
}

fn paragraph_span(xml: &str, ordinal: u32) -> Option<std::ops::Range<usize>> {
    let start = paragraph_occurrences(xml)?.get(ordinal as usize)?.tag.start;
    Some(start..start + element_span(&xml[start..], &[])?.end)
}

fn bookmark_text_span(paragraph: &str, path: [u32; 2]) -> Option<std::ops::Range<usize>> {
    let target = element_span(paragraph, &path)?;
    let element = paragraph.get(target.clone())?;
    let mut quote = None;
    let from = element.find(|ch| match quote {
        Some(open) if ch == open => {
            quote = None;
            false
        }
        None if matches!(ch, '\'' | '"') => {
            quote = Some(ch);
            false
        }
        _ => quote.is_none() && ch == '>',
    })? + 1;
    let to = element.rfind("</w:t")?;
    if element.get(from..to)?.contains('<') {
        return None;
    }
    Some(target.start + from..target.start + to)
}

impl EditingDoc {
    fn save_bookmark(
        &self,
        source: &SourceIndex,
        check: BodySourceCheck,
        retained: &Paragraph,
        key: &str,
        allocated: Option<&str>,
    ) -> Option<SessionSave> {
        let part = check.part.as_str();
        let ordinal = retained.source_ordinal?;
        let bytes = source.bytes();
        let mut parts = ooxml_opc::unzip_parts(&bytes).ok()?;
        let (_, body) = parts.iter_mut().find(|(path, _)| path == part)?;
        let numbered = check.numbered(body)?;
        let renumbered = check.renumbered();
        let xml = std::str::from_utf8(&numbered).ok()?;
        if UnusualSpots::find(xml)?.holds(ordinal) {
            return None;
        }
        let mut budget = ParseBudget::new(&source.parse_limits);
        budget.record_source_ordinals();
        let root = parse_source_part(&numbered, part, &mut budget).ok()??;
        let paragraph = root
            .child("w", "body")?
            .children_named("w", "p")
            .find(|p| p.paragraph_ordinal == Some(ordinal))?;
        let nodes: Vec<_> = paragraph.child_elements().collect();
        let props = usize::from(nodes.first()?.name == "w:pPr");
        let (start, rest) = nodes[props..].split_first()?;
        let collapsed = rest.first()?.name == "w:bookmarkEnd";
        let (end, runs) = if collapsed {
            rest.split_first()?
        } else {
            rest.split_last()?
        };
        let id = start.attributes.get("w:id")?;
        if start.name != "w:bookmarkStart"
            || end.name != "w:bookmarkEnd"
            || start.attributes.len() != 2
            || end.attributes.len() != 1
            || start.attributes.get("w:name")?.is_empty()
            || end.attributes.get("w:id")? != id
            || id.parse::<i32>().ok()?.to_string() != *id
            || id.starts_with('-')
            || !start.children.is_empty()
            || !end.children.is_empty()
        {
            return None;
        }
        let [first, tail @ ..] = runs else {
            return None;
        };
        let (index, target, suffix) = bookmark_run(first, collapsed)?;
        let trailing = match (tail, suffix) {
            ([], None) => String::new(),
            ([], Some(after_break)) => format!("\n{}", after_break.text_content()),
            ([second], None) if !collapsed => bookmark_run(second, false)?.1.text_content(),
            _ => return None,
        };
        let initial = target.text_content();
        let old = format!("{initial}{trailing}");
        if get_paragraph_text(retained) != old {
            return None;
        }
        let live = self.paragraph_segments(BODY_STORY, key).ok()??;
        let (text, at) = self.bookmark_edit(source, key, &old, &live, collapsed)?;
        if !trailing.is_empty() && (at == 0 || at >= utf16_len(&initial)) {
            return None;
        }
        let new = text.strip_suffix(&trailing)?;
        if (new.starts_with(' ') || new.ends_with(' ') || new.contains("  "))
            && target.attributes.get("xml:space").map(String::as_str) != Some("preserve")
        {
            return None;
        }
        if new.chars().any(
            |ch| matches!(ch, '\0'..='\u{1f}' | '\u{f000}'..='\u{f8ff}' | '\u{fffe}' | '\u{ffff}'),
        ) {
            return None;
        }
        if !new.is_empty() {
            let attrs = runs::attributes(&live.first()?.attributes).ok()?;
            if !matches!(
                runs::run_content(new, &runs::direct(&attrs)).as_slice(),
                [RunContent::Text { text, .. }] if text == new
            ) {
                return None;
            }
        }
        let span = paragraph_span(xml, ordinal)?;
        let path = [props as u32 + 1 + u32::from(collapsed), index];
        let range = bookmark_text_span(xml.get(span.clone())?, path)?;
        let mut edited = xml.to_owned();
        edited.replace_range(
            span.start + range.start..span.start + range.end,
            &docx_parse::serializer::escape_xml(new),
        );
        if let Some(id) = allocated {
            if retained.para_id.is_some() {
                return None;
            }
            let ids = BTreeMap::from([(ordinal, id.to_owned())]);
            edited = patch_paragraph_ids(&edited, &ids, true)?;
        }
        let changed = paragraph_span(&edited, ordinal)?;
        if xml[..span.start] != edited[..changed.start]
            || xml[span.end..] != edited[changed.end..]
            || edited == xml
        {
            return None;
        }
        let part = part.to_owned();
        check
            .verify(Some((body, edited.as_bytes())), &S13SaveReport::default())
            .ok()?;
        *body = edited.into_bytes();
        let saved = ooxml_opc::rezip_parts_preserving(&parts, &bytes).ok()?;
        let options = docx_parse::S9ParseOptions {
            source_ordinals: true,
            ..Default::default()
        };
        let (parsed, reopened) = source
            .as_opened(|| {
                docx_parse::parse_docx_s9_wire_parts_with_limits(
                    &saved,
                    options,
                    &source.parse_limits,
                )
            })
            .ok()?;
        let paragraph = source_paragraph(&parsed.document.package.document.content, ordinal)?;
        let offsets = paragraph.content.iter().filter_map(|item| match item {
            ParagraphContent::Inline(InlineNode::BookmarkStart(mark)) => {
                Some((true, mark.position.as_ref().and_then(|pos| pos.offset)))
            }
            ParagraphContent::Inline(InlineNode::BookmarkEnd(mark)) => {
                Some((false, mark.position.as_ref().and_then(|pos| pos.offset)))
            }
            _ => None,
        });
        let end = if collapsed { 0 } else { utf16_len(&text) };
        if parts != reopened
            || paragraph.para_id.as_deref() != allocated.or(retained.para_id.as_deref())
            || get_paragraph_text(paragraph) != text
            || !offsets.eq([(true, Some(0.0)), (false, Some(f64::from(end)))])
        {
            return None;
        }
        let fresh = EditingDoc::new(1);
        source
            .as_opened(|| {
                crate::seed::seed_stories_with_limits(&fresh, &saved, &source.parse_limits)
            })
            .ok()?;
        self.verify_bookmark_segments(&fresh, key, allocated, new, &renumbered)?;
        Some(SessionSave {
            bytes: saved,
            report: SessionSaveReport {
                changed_parts: vec![part],
                ..Default::default()
            },
        })
    }

    fn verify_bookmark_segments(
        &self,
        fresh: &EditingDoc,
        key: &str,
        allocated: Option<&str>,
        new: &str,
        renumbered: &HashSet<String>,
    ) -> Option<()> {
        let mut expected = self.story_segments(BODY_STORY).ok()?;
        let props = expected
            .iter_mut()
            .find_map(|segment| match &mut segment.content {
                SegmentContent::Pilcrow(props) if props.para_id == key => Some(props),
                _ => None,
            })?;
        if let Some(id) = allocated {
            props.para_id = id.to_owned();
        }
        if let Some(yrs::Any::Array(runs)) = props.values.get_mut("_originalRunBoundaries") {
            let yrs::Any::Map(first) = Arc::make_mut(runs).first_mut()? else {
                return None;
            };
            let first = Arc::make_mut(first);
            first.insert("text".to_owned(), yrs::Any::String(Arc::from(new)));
            if new.is_empty() {
                first.remove("marksKey");
            }
        }
        let numbered = |segments| without_number_sources(segments, renumbered);
        if numbered(fresh.story_segments(BODY_STORY).ok()?) != numbered(expected) {
            return None;
        }
        let stories = |doc: &EditingDoc| {
            let txn = doc.yrs_doc().transact();
            let stories = txn.get_map(crate::STORIES)?;
            Some(
                crate::live_stories(&stories, &txn)
                    .map(|(id, _)| id.to_owned())
                    .collect::<BTreeSet<_>>(),
            )
        };
        let ids = stories(self)?;
        if ids != stories(fresh)? {
            return None;
        }
        for id in ids {
            if self.story_paragraph_ids(&id).ok()? != fresh.story_paragraph_ids(&id).ok()?
                || (id != BODY_STORY
                    && numbered(self.story_segments(&id).ok()?)
                        != numbered(fresh.story_segments(&id).ok()?))
            {
                return None;
            }
        }
        Some(())
    }

    fn bookmark_edit(
        &self,
        source: &SourceIndex,
        key: &str,
        old: &str,
        live: &[StorySegment],
        collapsed: bool,
    ) -> Option<(String, u32)> {
        let mut text = String::new();
        for segment in live {
            match &segment.content {
                SegmentContent::Text(value) => text.push_str(value),
                SegmentContent::OtherEmbed { kind, .. } if kind == "break" => text.push('\n'),
                SegmentContent::Pilcrow(_) => {}
                _ => return None,
            }
        }
        let width = utf16_len(old);
        let length = utf16_len(&text);
        let at = self.bookmark_insert_offset(key, width, length)?;
        let seeded = EditingDoc::new(1);
        source
            .as_opened(|| {
                crate::seed::seed_stories_with_limits(
                    &seeded,
                    &source.bytes(),
                    &source.parse_limits,
                )
            })
            .ok()?;
        let mut expected = seeded.paragraph_segments(BODY_STORY, key).ok()??;
        if text.is_empty() {
            if !matches!(&expected.first()?.content, SegmentContent::Text(value) if value == old) {
                return None;
            }
            expected.remove(0);
        } else {
            let from = crate::segments::utf16_byte_offset(old, at)?;
            let to = crate::segments::utf16_byte_offset(&text, at + (length - width))?;
            let SegmentContent::Text(first) = &mut expected.first_mut()?.content else {
                return None;
            };
            first.get(..from)?;
            first.insert_str(from, text.get(from..to)?);
        }
        let SegmentContent::Pilcrow(props) = &mut expected.last_mut()?.content else {
            return None;
        };
        let yrs::Any::Array(markers) = props.values.get_mut("bookmarks")? else {
            return None;
        };
        let [_, yrs::Any::Map(end)] = Arc::make_mut(markers) else {
            return None;
        };
        let end_offset = if collapsed { 0 } else { length };
        Arc::make_mut(end).insert("offset".to_owned(), yrs::Any::from(end_offset));
        (expected == live).then_some((text, at))
    }

    fn bookmark_insert_offset(&self, key: &str, width: u32, length: u32) -> Option<u32> {
        let txn = self.yrs_doc().transact();
        let story = crate::story_text(&txn, BODY_STORY)?;
        let bounds = crate::op::para_bounds(&story, &txn)
            .into_iter()
            .find(|bounds| bounds.para_id == key)?;
        let metadata = self.source_metadata()?;
        if width == 0
            || bounds.len() != length
            || !metadata.is_seeded_paragraph(&txn, &story, BODY_STORY, bounds.pilcrow)
        {
            return None;
        }
        let position =
            crate::sticky_positions::sticky_index(&story, &txn, bounds.pilcrow, yrs::Assoc::After)?;
        let mark = position.id()?;
        let (clock, _) = metadata.seed_identity(BODY_STORY)?;
        let first = clock.checked_add(bounds.start)?;
        if first.checked_add(width)? != mark.clock {
            return None;
        }
        if length == 0 {
            return Some(0);
        }
        if length <= width {
            return None;
        }
        let snapshot = txn.snapshot();
        if snapshot
            .delete_set
            .get(&mark.client)
            .is_some_and(|deleted| {
                deleted
                    .ranges()
                    .any(|range| range.start < mark.clock && first < range.end)
            })
        {
            return None;
        }
        let shift = |offset: u32| {
            let id = yrs::ID::new(mark.client, first + offset);
            let sticky = yrs::StickyIndex::from_id(id, yrs::Assoc::After);
            sticky
                .reading_offset(&txn)?
                .index
                .checked_sub(bounds.start + offset)
        };
        let (mut low, mut high) = (0, width);
        while low < high {
            let mid = low + (high - low) / 2;
            if shift(mid)? == 0 {
                low = mid + 1;
            } else {
                high = mid;
            }
        }
        (low < width && shift(low)? == length - width).then_some(low)
    }
}

/// `segments` without what the `paragraphs` keep of the numbers their source had: an update changes
/// only what is shown.
fn without_number_sources(
    mut segments: Vec<StorySegment>,
    paragraphs: &HashSet<String>,
) -> Vec<StorySegment> {
    let mut first = 0;
    for at in 0..segments.len() {
        let SegmentContent::Pilcrow(props) = &mut segments[at].content else {
            continue;
        };
        if paragraphs.contains(&props.para_id) {
            props.values.remove("_originalRunBoundaries");
            for segment in &mut segments[first..at] {
                if let SegmentContent::OtherEmbed { payload, .. } = &mut segment.content {
                    for key in ["fieldData", "resultProjection", crate::seed::LINK_RUNS] {
                        payload.remove(key);
                    }
                }
            }
        }
        first = at + 1;
    }
    segments
}

fn bookmark_run(
    run: &XmlElement,
    collapsed: bool,
) -> Option<(u32, &XmlElement, Option<&XmlElement>)> {
    let children: Vec<_> = run.child_elements().collect();
    let index = usize::from(children.first()?.name == "w:rPr");
    let (text, tail) = children[index..].split_first()?;
    let plain = |node: &XmlElement| {
        node.name == "w:t"
            && !node.children.is_empty()
            && node
                .children
                .iter()
                .all(|node| matches!(node, XmlNode::Text(_)))
    };
    if run.name != "w:r" || !plain(text) {
        return None;
    }
    let suffix = match tail {
        [] => None,
        [br, suffix]
            if collapsed
                && br.name == "w:br"
                && br.attributes.is_empty()
                && br.children.is_empty()
                && plain(suffix) =>
        {
            Some(*suffix)
        }
        _ => return None,
    };
    Some((index as u32, *text, suffix))
}

fn refuse_deferrals(
    output: &ProjectionOutput,
    keys: &[String],
    written: &WrittenParagraphs,
    selective: bool,
) -> Result<(), Unsupported> {
    for deferral in &output.deferred {
        if deferral.story_id != BODY_STORY {
            continue;
        }
        if selective && !deferral.block && SOURCE_CONTAINER_KINDS.contains(&deferral.kind.as_str())
        {
            return Err(Unsupported::Story {
                family: deferral.family,
                kind: deferral.kind.clone(),
            });
        }
        match deferral.paragraph {
            None if (selective || written.later_comments) && deferral.kind == "commentRanges" => {}
            None if STORY_DEFERRALS_KEPT.contains(&deferral.kind.as_str()) => {}
            None => {
                return Err(Unsupported::Story {
                    family: deferral.family,
                    kind: deferral.kind.clone(),
                });
            }
            Some(_) if deferral.block => {}
            Some(_) if selective && deferral.kind == "sectionRanges" => {}
            Some(_)
                if deferral.family == ProjectionFamily::Fields
                    && RETAINED_SOURCE_KINDS.contains(&deferral.kind.as_str()) => {}
            Some(paragraph) => {
                let Some(key) = keys.get(paragraph) else {
                    continue;
                };
                let moved = deferral.kind.strip_prefix(MOVED);
                if moved.is_some() && written.taken_over.contains(key) {
                    continue;
                }
                if written.writes(key) {
                    if deferral.kind == "sectionRanges" && written.plain_text.contains_key(key)
                        || deferral.kind != "sectionRanges" && written.boxes.contains_key(key)
                    {
                        continue;
                    }
                    return Err(if deferral.kind == "sectionRanges" {
                        Unsupported::Sections
                    } else {
                        Unsupported::Paragraph {
                            family: deferral.family,
                            kind: moved.map_or_else(|| deferral.kind.clone(), unsourced),
                            paragraph,
                        }
                    });
                }
            }
        }
    }
    Ok(())
}

fn refuse_spanning_fields(
    output: &ProjectionOutput,
    keys: &[String],
    written: &WrittenParagraphs,
) -> Result<(), Unsupported> {
    let paragraphs =
        output
            .document
            .package
            .document
            .content
            .iter()
            .filter_map(|block| match block {
                BlockContent::Paragraph(paragraph) => Some(paragraph),
                _ => None,
            });
    for (paragraph_index, (paragraph, key)) in paragraphs.zip(keys).enumerate() {
        if written.writes(key) && paragraph.content.iter().any(holds_spanning_field) {
            return Err(Unsupported::Paragraph {
                family: ProjectionFamily::Fields,
                kind: "spanningField".to_owned(),
                paragraph: paragraph_index,
            });
        }
    }
    Ok(())
}

fn holds_spanning_field(content: &ParagraphContent) -> bool {
    let loose = |node: &InlineNode| match node {
        InlineNode::Run(run) => run.content.iter().any(|content| {
            matches!(
                content,
                RunContent::FieldChar { .. } | RunContent::InstrText { .. }
            )
        }),
        InlineNode::ComplexField(field) => [&field.structured_code, &field.structured_result]
            .into_iter()
            .flatten()
            .any(|content| content.block_count.is_some()),
        _ => false,
    };
    match content {
        ParagraphContent::Inline(node) => loose(node),
        ParagraphContent::Tracked(change) => change.content.iter().any(loose),
        _ => false,
    }
}

fn refuse_written_source_fields(
    source: &SourceIndex,
    part: &str,
    written: &WrittenParagraphs,
    keys: &[String],
    changed: impl Iterator<Item = u32>,
    rewrites_paragraph_properties: bool,
) -> Result<(), SessionSaveError> {
    let changed: BTreeSet<u32> = changed.collect();
    if changed.is_empty() && written.removed.is_empty() && written.inserted.is_empty() {
        return Ok(());
    }
    let xml = read_source_part(&source.bytes(), part).map_err(SessionSaveError::Write)?;
    refuse_written_source_fields_in_xml(
        source,
        part,
        written,
        keys,
        &changed,
        rewrites_paragraph_properties,
        &xml,
    )
}

fn refuse_written_source_fields_in_xml(
    source: &SourceIndex,
    part: &str,
    written: &WrittenParagraphs,
    keys: &[String],
    changed: &BTreeSet<u32>,
    rewrites_paragraph_properties: bool,
    xml: &[u8],
) -> Result<(), SessionSaveError> {
    let spanning = memchr::memmem::find(xml, b"<w:fldChar").is_some();
    let marked = rewrites_paragraph_properties
        && !changed.is_empty()
        && memchr::memmem::find(xml, b"rPrChange").is_some();
    if spanning || marked {
        let mut budget = ParseBudget::new(&source.parse_limits);
        budget.record_source_ordinals();
        if let Some(body) = parse_source_part(xml, part, &mut budget)
            .map_err(|error| SessionSaveError::Write(error.to_string()))?
        {
            if spanning {
                refuse_source_spanning_fields(written, &body, keys, changed.iter().copied())?;
            }
            if marked {
                refuse_source_mark_revisions(written, &body, keys, changed)?;
            }
        }
    }
    Ok(())
}

/// Refuses a changed paragraph whose mark holds a tracked formatting change, which the paragraph
/// model does not keep.
fn refuse_source_mark_revisions(
    written: &WrittenParagraphs,
    source: &XmlElement,
    keys: &[String],
    changed: &BTreeSet<u32>,
) -> Result<(), Unsupported> {
    let Some(body) = source.child("w", "body") else {
        return Ok(());
    };
    let mut pending = vec![body];
    while let Some(node) = pending.pop() {
        if let Some(ordinal) = node
            .paragraph_ordinal
            .filter(|ordinal| changed.contains(ordinal))
            && node
                .child("w", "pPr")
                .and_then(|properties| properties.child("w", "rPr"))
                .is_some_and(|mark| mark.child("w", "rPrChange").is_some())
        {
            return Err(Unsupported::Paragraph {
                family: ProjectionFamily::Markers,
                kind: "rPrChange".to_owned(),
                paragraph: source_paragraph_index(written, body, keys, ordinal),
            });
        }
        pending.extend(node.child_elements());
    }
    Ok(())
}

fn source_paragraph_index(
    written: &WrittenParagraphs,
    body: &XmlElement,
    keys: &[String],
    ordinal: u32,
) -> usize {
    written
        .seeded
        .iter()
        .find(|&(_, at)| *at == ordinal)
        .and_then(|(key, _)| keys.iter().position(|live| live == key))
        .unwrap_or_else(|| {
            story_block_elements(body)
                .into_iter()
                .filter_map(|(_, block)| block.paragraph_ordinal)
                .take_while(|at| *at < ordinal)
                .count()
        })
}

fn refuse_source_spanning_fields(
    written: &WrittenParagraphs,
    source: &XmlElement,
    keys: &[String],
    changed: impl Iterator<Item = u32>,
) -> Result<(), Unsupported> {
    let Some(body) = source.child("w", "body") else {
        return Ok(());
    };
    let mut edits: BTreeSet<_> = changed
        .chain(written.removed.iter().copied())
        .map(|ordinal| (ordinal, Equal))
        .collect();
    edits.extend(written.inserted.iter().map(|anchor| {
        let (ordinal, after) = anchor.position();
        (ordinal, if after { Greater } else { Less })
    }));
    let field_error = |ordinal| Unsupported::Paragraph {
        family: ProjectionFamily::Fields,
        kind: "spanningField".to_owned(),
        paragraph: source_paragraph_index(written, body, keys, ordinal),
    };
    let mut openings = Vec::new();
    let mut pending = vec![(body, None)];
    while let Some((node, ordinal)) = pending.pop() {
        if node.matches_name("w", "txbxContent") {
            continue;
        }
        let ordinal = node.paragraph_ordinal.or(ordinal);
        if node.matches_name("mc", "AlternateContent") {
            if let Some(branch) = node
                .child("mc", "Choice")
                .or_else(|| node.child("mc", "Fallback"))
            {
                pending.push((branch, ordinal));
            }
        } else {
            pending.extend(node.children.iter().rev().filter_map(|child| match child {
                XmlNode::Element(child) => Some((child, ordinal)),
                _ => None,
            }));
        }
        let Some(ordinal) = ordinal else { continue };
        if node.name != "w:fldChar" {
            continue;
        }
        match node.attribute(Some("w"), "fldCharType") {
            Some("begin") => openings.push(ordinal),
            Some("end") => {
                let affected = match openings.pop() {
                    Some(begin) if begin != ordinal => edits
                        .range((begin.min(ordinal), Equal)..=(begin.max(ordinal), Equal))
                        .next(),
                    None => edits.get(&(ordinal, Equal)),
                    _ => None,
                };
                if let Some(&(affected, _)) = affected {
                    return Err(field_error(affected));
                }
            }
            _ => {}
        }
    }
    if let Some(begin) = openings.into_iter().min()
        && let Some(&(affected, _)) = edits.range((begin, Equal)..).next()
    {
        return Err(field_error(affected));
    }
    Ok(())
}

fn body_part(identities: &ParagraphIdentities) -> String {
    identities
        .paragraphs
        .iter()
        .find_map(|identity| match (&identity.paragraph, &identity.source) {
            (ParagraphRef::Session { story, .. }, Some(source)) if story == BODY_STORY => {
                Some(source.part_uri.trim_start_matches('/').to_owned())
            }
            _ => None,
        })
        .unwrap_or_else(|| "word/document.xml".to_owned())
}

fn synthetic_keys(identities: &ParagraphIdentities) -> BTreeSet<String> {
    identities
        .paragraphs
        .iter()
        .filter(|identity| identity.origin == ParagraphOrigin::Synthetic)
        .filter_map(|identity| match &identity.paragraph {
            ParagraphRef::Session { story, para_id } if story == BODY_STORY => {
                Some(para_id.clone())
            }
            _ => None,
        })
        .collect()
}

fn retain_nested_text(
    blocks: &mut [BlockContent],
    mut text: BTreeMap<u32, (String, bool)>,
) -> Result<(), Unsupported> {
    fn apply(
        blocks: &mut [BlockContent],
        text: &mut BTreeMap<u32, (String, bool)>,
    ) -> Result<(), Unsupported> {
        for block in blocks {
            if text.is_empty() {
                break;
            }
            match block {
                BlockContent::Paragraph(paragraph) => {
                    let Some((text, inherited)) = paragraph
                        .source_ordinal
                        .and_then(|ordinal| text.remove(&ordinal))
                    else {
                        continue;
                    };
                    let paragraph = Arc::make_mut(paragraph);
                    let mut run = match paragraph.content.as_slice() {
                        [] => Run {
                            node_type: RunType::Run,
                            formatting: None,
                            property_changes: None,
                            content: Vec::new(),
                            direction_scopes: Vec::new(),
                        },
                        [ParagraphContent::Inline(InlineNode::Run(run))]
                            if run
                                .content
                                .iter()
                                .all(|content| matches!(content, RunContent::Text { .. })) =>
                        {
                            if inherited && run.formatting.is_some() {
                                return Err(Unsupported::NestedParagraph);
                            }
                            run.clone()
                        }
                        _ => return Err(Unsupported::NestedParagraph),
                    };
                    paragraph.content.clear();
                    if !text.is_empty() {
                        let mut content = retained_run_content(&text)?;
                        if let (
                            [
                                RunContent::Text {
                                    preserve_space: Some(true),
                                    ..
                                },
                            ],
                            [RunContent::Text { preserve_space, .. }],
                        ) = (run.content.as_slice(), content.as_mut_slice())
                        {
                            *preserve_space = Some(true);
                        }
                        run.content = content;
                        paragraph
                            .content
                            .push(ParagraphContent::Inline(InlineNode::Run(run)));
                    }
                }
                BlockContent::Table(table) => {
                    for row in &mut Arc::make_mut(table).rows {
                        for cell in &mut row.cells {
                            apply(&mut cell.content, text)?;
                        }
                    }
                }
                BlockContent::BlockSdt(sdt)
                    if !matches!(
                        sdt.properties.lock.as_deref(),
                        Some("contentLocked" | "sdtContentLocked")
                    ) =>
                {
                    apply(&mut Arc::make_mut(sdt).content, text)?;
                }
                BlockContent::BlockSdt(_) | BlockContent::RawXml(_) => {}
            }
        }
        Ok(())
    }
    apply(blocks, &mut text)?;
    if !text.is_empty() {
        return Err(Unsupported::NestedParagraph);
    }
    Ok(())
}

fn retained_run_content(text: &str) -> Result<Vec<RunContent>, Unsupported> {
    let mut content = Vec::new();
    let mut start = 0;
    let xml_space = |ch: char| matches!(ch, ' ' | '\t' | '\n' | '\r');
    let plain = |text: &str| RunContent::Text {
        preserve_space: (text.starts_with(xml_space)
            || text.ends_with(xml_space)
            || text.contains("  "))
        .then_some(true),
        text: text.to_owned(),
    };
    for (index, ch) in text.char_indices() {
        let run = match ch {
            '\t' => RunContent::Tab,
            '\u{ad}' => RunContent::SoftHyphen,
            '\u{2011}' => RunContent::NoBreakHyphen,
            '\n' | '\u{b}' | '\u{c}' => return Err(Unsupported::NestedParagraph),
            _ => continue,
        };
        if start < index {
            content.push(plain(&text[start..index]));
        }
        content.push(run);
        start = index + ch.len_utf8();
    }
    if start < text.len() {
        content.push(plain(&text[start..]));
    }
    Ok(content)
}

fn only_breaks(paragraph: &Paragraph) -> bool {
    paragraph.content.iter().all(|node| match node {
        ParagraphContent::Inline(InlineNode::Run(run)) => run.content.iter().all(|content| {
            matches!(
                content,
                RunContent::Break { break_type: Some(kind), .. } if kind == "page" || kind == "column"
            )
        }),
        _ => false,
    })
}

fn projection_input(
    options: &SessionSaveOptions,
    root_stories: Option<BTreeSet<String>>,
) -> ProjectionInput {
    ProjectionInput {
        root_stories,
        revision_ids: options
            .revision_ids
            .iter()
            .map(|(id, numbers)| {
                let ids = ProjectionRevisionIds {
                    insertion: numbers.insertion.map(f64::from),
                    deletion: numbers.deletion.map(f64::from),
                };
                (id.clone(), ids)
            })
            .collect(),
        ..ProjectionInput::default()
    }
}

fn save_options(options: &SessionSaveOptions) -> S13SaveOptions {
    S13SaveOptions {
        update_modified_date: options.update_modified_date,
        modified_by: options.modified_by.clone(),
    }
}

fn package_request(
    package: S9PackageWire,
    determinism: SerializerDeterminism,
    options: S13SaveOptions,
) -> S13SaveRequest {
    S13SaveRequest {
        determinism,
        document: body_from_wire(package.document),
        header_entries: package.header_entries.unwrap_or_default(),
        footer_entries: package.footer_entries.unwrap_or_default(),
        footnotes: package.footnotes.unwrap_or_default(),
        endnotes: package.endnotes.unwrap_or_default(),
        footnote_separators: package.footnote_separators.unwrap_or_default(),
        endnote_separators: package.endnote_separators.unwrap_or_default(),
        relationship_entries: package.relationship_entries,
        numbering: Some(package.numbering),
        options,
        selective: None,
        paragraph_ids: None,
    }
}

fn save_request(
    document: S9DocumentWire,
    keys: &[String],
    synthetic: &BTreeSet<String>,
    written: &WrittenParagraphs,
    determinism: SerializerDeterminism,
    options: S13SaveOptions,
    mut paragraph_ids: S13ParagraphIds,
    mut origins: BTreeMap<String, docx_parse::serializer::FieldOrigins>,
) -> Result<S13SaveRequest, SessionSaveError> {
    let mut package = document.package;
    let wire = &mut package.document;
    let paragraphs = wire
        .content
        .iter()
        .filter(|block| matches!(block, BlockContent::Paragraph(_)))
        .count();
    if paragraphs != keys.len() {
        return Err(SessionSaveError::Write(format!(
            "the body projection holds {paragraphs} paragraphs for {} session paragraphs",
            keys.len()
        )));
    }
    let mut keys = keys.iter();
    let mut removed = Vec::new();
    let mut block_index = 0;
    let mut inserted = 0;
    wire.content.retain_mut(|block| {
        let index = block_index;
        block_index += 1;
        let BlockContent::Paragraph(paragraph) = block else {
            return true;
        };
        let key = keys.next().expect("one session key per body paragraph");
        if synthetic.contains(key) && only_breaks(paragraph) {
            removed.push(index);
            return false;
        }
        if let Some(origins) = origins.remove(key) {
            if paragraph_ids.opened_fields.is_empty() {
                paragraph_ids
                    .opened_fields
                    .push((origins.part.clone(), None));
            }
            Arc::make_mut(paragraph).field_origins = Some(origins);
        }
        if let Some(&ordinal) = written.seeded.get(key) {
            if paragraph.source_ordinal != Some(ordinal) {
                Arc::make_mut(paragraph).source_ordinal = Some(ordinal);
            }
        } else {
            inserted += 1;
        }
        true
    });
    if written.inserted.len() > inserted {
        return Err(Unsupported::NestedParagraph.into());
    }
    for section in wire.sections.iter_mut().flatten() {
        section.content_start -= removed.partition_point(|&index| index < section.content_start);
        section.content_end -= removed.partition_point(|&index| index < section.content_end);
    }
    let mut request = package_request(package, determinism, options);
    request.paragraph_ids = Some(paragraph_ids);
    Ok(request)
}

fn body_from_wire(wire: S9DocumentBodyWire) -> DocumentBody {
    let sections = wire.sections.map(|sections| {
        sections
            .into_iter()
            .map(|section| section_from_wire(section, &wire.content))
            .collect()
    });
    DocumentBody {
        content: wire.content,
        sections,
        final_section_properties: wire.final_section_properties,
        custom_root_bindings: wire.custom_root_bindings,
        comments: wire.comments,
    }
}

fn section_from_wire(section: S9SectionWire, content: &[BlockContent]) -> Section {
    Section {
        id: section.id,
        properties: section.properties,
        content: content
            .get(section.content_start..section.content_end)
            .unwrap_or_default()
            .to_vec(),
    }
}

fn keeps_body_source(
    original: &[u8],
    saved: &[u8],
    written: &WrittenParagraphs,
    identities: &ParagraphIdentities,
    body_part: &str,
) -> Option<bool> {
    let original = std::str::from_utf8(original).ok()?;
    let saved = std::str::from_utf8(saved).ok()?;
    let original_paragraphs = paragraph_occurrences(original)?;
    let saved_paragraphs = paragraph_occurrences(saved)?;
    let mut anchors = written.inserted.iter().peekable();
    let mut saved_order = saved_paragraphs.iter();
    let edited_original: BTreeSet<u32> = written
        .changed
        .iter()
        .map(|key| written.seeded[key])
        .chain(written.removed.iter().copied())
        .collect();
    let spots = UnusualSpots::find(original).unwrap_or_default();
    let mut edited_saved = BTreeSet::new();
    let mut ids = BTreeMap::new();
    let gains_paragraphs = saved_paragraphs.len() + written.removed.len()
        > original_paragraphs.len() + written.inserted.len();
    // A shape in a new paragraph brings the paragraphs of its text along.
    let take_inserted = |saved_order: &mut std::slice::Iter<'_, ParagraphOccurrence>| {
        let paragraph = saved_order.next()?;
        if gains_paragraphs {
            let (holds, _) = nested_paragraphs(saved, &saved_paragraphs, paragraph)?;
            if holds > 0 {
                saved_order.nth(holds - 1)?;
            }
        }
        Some(paragraph.ordinal)
    };
    let mut skipped_until = 0;
    for paragraph in &original_paragraphs {
        if paragraph.tag.start < skipped_until {
            continue;
        }
        let ordinal = paragraph.ordinal;
        while anchors
            .next_if(|anchor| **anchor == SpliceAnchor::Before(ordinal))
            .is_some()
        {
            edited_saved.insert(take_inserted(&mut saved_order)?);
        }
        if !written.removed.contains(&ordinal) {
            let saved_paragraph = saved_order.next()?;
            if edited_original.contains(&ordinal) {
                edited_saved.insert(saved_paragraph.ordinal);
                if spots.holds(ordinal) {
                    let before = &original[paragraph.tag.start..];
                    let after = &saved[saved_paragraph.tag.start..];
                    let before = &before[element_span(before, &[])?];
                    let after = &after[element_span(after, &[])?];
                    if !spots.edit_keeps(ordinal, before, Some(after)) {
                        return Some(false);
                    }
                }
                if let Some((keeps, _)) = written.keeps.get(&ordinal) {
                    let before = &original[paragraph.tag.start..];
                    let before = &before[element_span(before, &[])?];
                    let after = &saved[saved_paragraph.tag.start..];
                    let mut after = after[element_span(after, &[])?].to_owned();
                    if let (None, Some(id)) = (&paragraph.para_id, &saved_paragraph.para_id) {
                        after = after.replacen(&format!(r#" w14:paraId="{id}""#), "", 1);
                    }
                    let ahead = &original[..paragraph.tag.start + before.len()];
                    let kept = match keeps {
                        Keeps::AllButText => changes_one_text(before, &after),
                        Keeps::AllButSuggestions(text) => {
                            holds_letters(&after, text)
                                && (changes_one_text(before, &after)
                                    || rejects_to_source(before, &after))
                        }
                    };
                    if !kept || written.later_comments && holds_comment_marks(ahead) {
                        return Some(false);
                    }
                }
                if gains_paragraphs {
                    // A shape put into the paragraph brings the paragraphs of its text along.
                    let (held, end) = nested_paragraphs(original, &original_paragraphs, paragraph)?;
                    let (holds, _) = nested_paragraphs(saved, &saved_paragraphs, saved_paragraph)?;
                    if holds > held {
                        skipped_until = end;
                        saved_order.nth(holds - 1)?;
                    }
                }
                if let Some(&child) = written.property_children.get(&ordinal) {
                    let before = &original[paragraph.tag.start..];
                    let after = &saved[saved_paragraph.tag.start..];
                    if before[element_span(before, &[child])?]
                        != after[element_span(after, &[child])?]
                    {
                        return Some(false);
                    }
                }
            } else if paragraph.para_id != saved_paragraph.para_id {
                ids.insert(ordinal, saved_paragraph.para_id.clone()?);
            }
        } else if spots.holds(ordinal) {
            let removed = &original[paragraph.tag.start..];
            if !spots.edit_keeps(ordinal, &removed[element_span(removed, &[])?], None) {
                return Some(false);
            }
        }
        while anchors
            .next_if(|anchor| **anchor == SpliceAnchor::After(ordinal))
            .is_some()
        {
            edited_saved.insert(take_inserted(&mut saved_order)?);
        }
    }
    if saved_order.next().is_some() || anchors.next().is_some() {
        return Some(false);
    }
    let patched;
    let (original, original_paragraphs) = if ids.is_empty() {
        (original, original_paragraphs)
    } else {
        let allowed: BTreeMap<_, _> = identities
            .paragraphs
            .iter()
            .filter_map(|identity| {
                let source = identity.source.as_ref()?;
                (source.part_uri.trim_start_matches('/') == body_part)
                    .then_some((source.paragraph_ordinal, identity.ooxml_para_id.as_ref()?))
            })
            .collect();
        if !ids
            .iter()
            .all(|(ordinal, id)| allowed.get(ordinal) == Some(&id))
        {
            return Some(false);
        }
        patched = patch_paragraph_ids(original, &ids, true)?;
        (patched.as_str(), paragraph_occurrences(&patched)?)
    };
    let mut original_slices =
        unedited_body_slices(original, &original_paragraphs, &edited_original)?;
    let mut saved_slices = unedited_body_slices(saved, &saved_paragraphs, &edited_saved)?;
    if original_slices
        .iter()
        .copied()
        .flat_map(str::bytes)
        .eq(saved_slices.iter().copied().flat_map(str::bytes))
    {
        return Some(true);
    }
    let Some(saved_id) = edited_saved
        .iter()
        .find_map(|&ordinal| saved_paragraphs[ordinal as usize].para_id.as_ref())
    else {
        return Some(false);
    };
    let original_child = element_span(original, &[0])?;
    let saved_child = element_span(saved, &[0])?;
    let root_sample = format!(
        "{}<w:p/>{}",
        &original[..original_child.start],
        &original[original_child.end..],
    );
    let root_sample =
        patch_paragraph_ids(&root_sample, &BTreeMap::from([(0, saved_id.clone())]), true)?;
    let sample_child = element_span(&root_sample, &[0])?;
    if root_sample[..sample_child.start] != saved[..saved_child.start] {
        return Some(false);
    }
    original_slices[0] = original_slices[0].get(original_child.start..)?;
    saved_slices[0] = saved_slices[0].get(saved_child.start..)?;
    Some(
        original_slices
            .into_iter()
            .flat_map(str::bytes)
            .eq(saved_slices.into_iter().flat_map(str::bytes)),
    )
}

/// How many paragraphs lie inside `paragraph`, and where it ends.
fn nested_paragraphs(
    xml: &str,
    paragraphs: &[ParagraphOccurrence],
    paragraph: &ParagraphOccurrence,
) -> Option<(usize, usize)> {
    let start = paragraph.tag.start;
    let end = start + element_span(&xml[start..], &[])?.end;
    let count = paragraphs[paragraph.ordinal as usize + 1..]
        .iter()
        .take_while(|inner| inner.tag.start < end)
        .count();
    Some((count, end))
}

fn holds_comment_marks(xml: &str) -> bool {
    ["commentRangeStart", "commentRangeEnd", "commentReference"]
        .iter()
        .any(|name| xml.contains(name))
}

fn unedited_body_slices<'a>(
    xml: &'a str,
    paragraphs: &[ParagraphOccurrence],
    edited: &BTreeSet<u32>,
) -> Option<Vec<&'a str>> {
    let mut slices = Vec::new();
    let mut end = 0;
    for &ordinal in edited {
        let start = paragraphs.get(ordinal as usize)?.tag.start;
        if start >= end {
            slices.push(&xml[end..start]);
            end = start + element_span(&xml[start..], &[])?.end;
        }
    }
    slices.push(&xml[end..]);
    Some(slices)
}

fn read_source_part(source: &[u8], part: &str) -> Result<Vec<u8>, String> {
    #[cfg(test)]
    SOURCE_PART_READS.set(SOURCE_PART_READS.get() + 1);
    ooxml_opc::unzip_parts_where(source, ooxml_opc::MAX_TOTAL_UNCOMPRESSED_BYTES, |name| {
        name == part
    })?
    .pop()
    .map(|(_, bytes)| bytes)
    .ok_or_else(|| format!("source part {part} is missing"))
}

#[cfg(test)]
mod exact_tests {
    use super::{changes_one_text, holds_letters, rejects_to_source};

    const BOLD: &str = "<w:rPr><w:b/></w:rPr>";

    fn paragraph(runs: &str) -> String {
        format!(
            r#"<w:p><w:pPr><w:shd w:val="solid" w:themeColor="accent1"/></w:pPr>{runs}<w:permStart w:id="7"/><w:r><w:t>End</w:t></w:r></w:p>"#
        )
    }

    fn run(text: &str) -> String {
        format!(r#"<w:r w:rsidR="00000001">{BOLD}<w:t>{text}</w:t></w:r>"#)
    }

    #[test]
    fn one_changed_text_keeps_every_other_byte() {
        let source = paragraph(&run("Łódź"));
        for runs in [
            run("Łód"),
            run("Łodź"),
            run("ŁóXdź"),
            run("Łódź ").replace("<w:t>", r#"<w:t xml:space="preserve">"#),
            run("Łó") + &run("X") + &run("dź"),
            run("X") + &run("Łódź"),
            run("Łódź") + &run("X"),
            run("Łódź") + "<w:r><w:t>X</w:t></w:r>",
        ] {
            assert!(changes_one_text(&source, &paragraph(&runs)), "{runs}");
        }
    }

    #[test]
    fn a_new_run_looks_like_one_beside_it() {
        let typed = |look: &str| format!("<w:r>{look}<w:t>X</w:t></w:r>");
        let plain = "<w:r><w:t>lantern</w:t></w:r>";
        let left = ["<w:bCs/>", r#"<w:bdr w:val="single" w:sz="4"/>"#, "<w:i/>"];
        let left = left.map(|look| format!("<w:rPr>{look}</w:rPr>"));
        // Between a bold run and a plain one, between their halves, and in front of both.
        for (before, after) in [
            (run("Copper"), plain.to_owned()),
            (run("Cop"), run("per") + plain),
            (String::new(), run("Copper") + plain),
        ] {
            let source = paragraph(&(run("Copper") + plain));
            let written = |look: &str| paragraph(&(before.clone() + &typed(look) + &after));
            for look in ["", BOLD] {
                assert!(changes_one_text(&source, &written(look)), "{before} {look}");
            }
            for look in &left {
                assert!(
                    !changes_one_text(&source, &written(look)),
                    "{before} {look}"
                );
            }
        }
        // A run without text, or one in a link, is not beside it.
        for other in [
            "<w:r>{}<w:lastRenderedPageBreak/></w:r>",
            "<w:r>{}<w:t></w:t></w:r>",
            r#"<w:r>{}<w:t xml:space="default"></w:t></w:r>"#,
            "<w:r>{}<w:t xml:space=\"default\"/>\n  </w:r>",
            "<w:r><w:ruby><w:rubyBase><w:r>{}<w:t>a</w:t></w:r></w:rubyBase></w:ruby><w:t>z</w:t></w:r>",
            r#"<w:r>{}<w:footnoteReference w:id="1"/></w:r>"#,
            r#"<w:hyperlink w:anchor="a"><w:r>{}<w:t>link</w:t></w:r></w:hyperlink>"#,
        ] {
            let other = other.replace("{}", &left[1]);
            for (before, after) in [
                (run("Copper"), other.clone() + plain),
                (run("Copper") + &other, plain.to_owned()),
            ] {
                let source = paragraph(&(before.clone() + &after));
                let written = |look: &str| paragraph(&(before.clone() + &typed(look) + &after));
                assert!(changes_one_text(&source, &written("")), "{source}");
                assert!(!changes_one_text(&source, &written(&left[1])), "{source}");
            }
        }
        // One whose text says something about its spaces is.
        let bold = format!(r#"<w:r>{BOLD}<w:t xml:space="default">lantern</w:t></w:r>"#);
        for (before, after) in [
            (bold.clone(), plain.to_owned()),
            (plain.to_owned(), bold.clone()),
            (run("A>"), plain.to_owned()),
            (plain.to_owned(), run(">")),
        ] {
            let source = paragraph(&(before.clone() + &after));
            let written = paragraph(&(before + &typed(BOLD) + &after));
            assert!(changes_one_text(&source, &written), "{source}");
        }
        let empty = |runs: &str| format!("<w:p><w:pPr>{BOLD}<w:sectPr/></w:pPr>{runs}</w:p>");
        for (look, kept) in [("", true), (BOLD, true), (left[0].as_str(), false)] {
            let written =
                empty(&typed(look)).replace("<w:b/></w:rPr><w:t>", "<w:b /></w:rPr><w:t>");
            assert_eq!(changes_one_text(&empty(""), &written), kept, "{look}");
        }
    }

    #[test]
    fn a_paragraph_written_from_the_model_is_not_one_changed_text() {
        let source = paragraph(&(run("Copper") + &run("lantern")));
        let typed = paragraph(&(run("CoXpper") + &run("lantern")));
        assert!(changes_one_text(&source, &typed));
        // Word drops the space of the second one.
        let spaced = run(" Cop").replace("<w:t>", r#"<w:t xml:space="preserve">"#);
        let grown = paragraph(&spaced.replace("Cop", "CoXp"));
        let spaced = paragraph(&spaced);
        assert!(changes_one_text(&spaced, &grown));
        assert!(!changes_one_text(
            &spaced,
            &grown.replace(r#" xml:space="preserve""#, "")
        ));
        // Word does not show the space of the first one, or how the run of the empty one looks.
        for (from, to) in [("Copper ", "CoXpper "), ("", "Amber")] {
            let source = paragraph(&(run(from) + &run("lantern")));
            let written = source.replacen(&format!("<w:t>{from}<"), &format!("<w:t>{to}<"), 1);
            let marked = written.replacen(
                &format!("<w:t>{to}<"),
                &format!(r#"<w:t xml:space="preserve">{to}<"#),
                1,
            );
            for written in [written, marked] {
                assert!(!changes_one_text(&source, &written), "{written}");
            }
        }
        for hidden in [
            "<w:t>&#32;lantern<",
            "<w:t>lantern&#x20;<",
            "<w:t>&#10;lantern<",
            "<w:t>&#x0A;lantern<",
            r#"<w:t xml:space="default">lantern <"#,
        ] {
            let shown = hidden.replace(r#" xml:space="default""#, "");
            let shown = shown.replace("&#32;", " ").replace("&#x20;", " ");
            let shown = shown.replace("&#10;", "\n").replace("&#x0A;", "\n");
            let shown = shown.replace("lantern", "lanXtern");
            let shown = shown.replace("<w:t>", r#"<w:t xml:space="preserve">"#);
            let source = source.replace("<w:t>lantern<", hidden);
            let written = source.replace(hidden, &shown);
            assert_ne!(source, written);
            assert!(!changes_one_text(&source, &written), "{written}");
        }
        for quoted in ["&#8220;lantern&#x201D;", "&#160;lantern", "a&#32;b;"] {
            let source = source.replace("lantern", quoted);
            let written = source.replace("Copper", "CoXpper");
            let typed = source.replace(quoted, &quoted.replacen(';', ";X", 1));
            assert!(changes_one_text(&source, &written), "{written}");
            assert!(changes_one_text(&source, &typed), "{typed}");
        }
        // The edit is not in the file.
        assert!(!changes_one_text(&source, &source));
        for (from, to) in [
            (r#" w:themeColor="accent1""#, ""),
            (r#"<w:permStart w:id="7"/>"#, ""),
            (
                r#"</w:t></w:r><w:r w:rsidR="00000001"><w:rPr><w:b/></w:rPr><w:t>"#,
                "",
            ),
            (
                "Xpper</w:t>",
                "</w:t></w:r><w:r><w:t>X</w:t></w:r><w:r><w:t>pper</w:t>",
            ),
            ("Xpper</w:t>", "X</w:t><w:tab/><w:t>pper</w:t>"),
            ("lantern", "lanterns"),
            ("<w:b/></w:rPr><w:t>CoX", "<w:i/></w:rPr><w:t>CoX"),
        ] {
            let written = typed.replacen(from, to, 1);
            assert_ne!(written, typed);
            assert!(!changes_one_text(&source, &written), "{written}");
        }
    }

    #[test]
    fn rejected_suggestions_give_the_source_back() {
        let spaced = |text: &str| run(text).replace("<w:t>", r#"<w:t xml:space="preserve">"#);
        let source = paragraph(&(spaced("Beta &amp; ") + "<w:r><w:pgNum/><w:t>moon</w:t></w:r>"));
        let gone = |text: &str| {
            let run = run(text).replace("w:t>", "w:delText>");
            format!(r#"<w:del w:id="1" w:author="Ann">{run}</w:del>"#)
        };
        let put = |text: &str| format!(r#"<w:ins w:id="2" w:author="Ann">{}</w:ins>"#, run(text));
        let kept = paragraph(
            &(run("Be")
                + &gone("t")
                + &put("X")
                + &spaced("a &amp; ")
                + "<w:r><w:pgNum/><w:t>moon</w:t></w:r>"),
        );
        let text = "BetXa & moonEnd";
        assert!(rejects_to_source(&source, &kept) && holds_letters(&kept, text));
        for (from, to) in [
            // Text the model lost, wrote twice, in another order, or outside a suggestion.
            ("<w:t>Be</w:t>", "<w:t>B</w:t>"),
            ("moon", "moonmoon"),
            ("moon", "omon"),
            ("<w:t>End</w:t>", "<w:t>Edn</w:t>"),
            (
                r#"<w:ins w:id="2" w:author="Ann">"#,
                r#"<w:ins w:id="2" w:author="Ann"/>"#,
            ),
            // Text on the other side of a mark or of a page number.
            (
                r#"<w:permStart w:id="7"/><w:r><w:t>End</w:t></w:r>"#,
                r#"<w:r><w:t>End</w:t></w:r><w:permStart w:id="7"/>"#,
            ),
            ("<w:pgNum/><w:t>moon</w:t>", "<w:t>moon</w:t><w:pgNum/>"),
            (r#"<w:t xml:space="preserve">a"#, "<w:t>a"),
            // What the model does not know.
            ("<w:pgNum/>", ""),
            (r#" w:themeColor="accent1""#, ""),
            (
                r#"<w:r w:rsidR="00000001"><w:rPr><w:b/></w:rPr><w:t xml:space="preserve">a "#,
                r#"<w:r><w:t xml:space="preserve">a "#,
            ),
        ] {
            let written = kept.replacen(from, to, 1);
            assert_ne!(written, kept, "{from}");
            assert!(!rejects_to_source(&source, &written), "{written}");
        }
        // A suggestion with other letters than the session has, and one in another place.
        assert!(rejects_to_source(&source, &kept.replacen(">X<", ">Y<", 1)));
        for text in ["BetYa & moonEnd", "BeXta & moonEnd", "Beta & moonEnd"] {
            assert!(!holds_letters(&kept, text), "{text}");
        }
        assert!(!rejects_to_source(&kept, &kept));
    }
}

#[cfg(test)]
mod inline_tests {
    use super::*;
    use crate::seed::fixture::{Package, image, para, run};
    use crate::{
        EditCtx, FormatPolicy, InlineFormatDelta, ParaSelector, Patch, Position, StoryRange,
    };

    fn inline_atom(kind: &str) -> String {
        if kind == "image" {
            image("rIdImage", "Copper").replace(
                "</pic:pic>",
                concat!(
                    "<pic:spPr><a:xfrm>",
                    r#"<a:ext cx="914400" cy="457200"/>"#,
                    "</a:xfrm></pic:spPr></pic:pic>"
                ),
            )
        } else {
            concat!(
                r#"<w:sdt><w:sdtPr><w:id w:val="9"/><w:text/></w:sdtPr>"#,
                "<w:sdtContent><w:r><w:t>Violet</w:t></w:r></w:sdtContent></w:sdt>"
            )
            .to_owned()
        }
    }

    fn inline_package(content: &str) -> Vec<u8> {
        Package::new(&para("1A000001", content))
            .rel("rIdImage", "image", "media/image1.png")
            .bytes()
    }

    fn fixture(kind: &str, leading: bool) -> (Vec<u8>, String) {
        let atom = inline_atom(kind);
        let bold = "<w:r><w:rPr><w:b/></w:rPr><w:t>Gold</w:t></w:r>";
        let text = run("Oryx");
        let content = if leading {
            format!("{atom}{text}{bold}")
        } else {
            format!("{text}{bold}{atom}")
        };
        (inline_package(&content), atom)
    }

    fn seeded(bytes: &[u8]) -> EditingDoc {
        let doc = EditingDoc::new(1);
        crate::seed_from_docx(&doc, bytes).unwrap();
        doc
    }

    fn insert(doc: &EditingDoc, at: u32) {
        doc.insert_text(
            &EditCtx::local("", ""),
            Position::new("body", at),
            "X",
            FormatPolicy::Inherit,
        )
        .unwrap();
    }

    fn assert_inline_refusal(doc: &EditingDoc, kind: &str, case: &str) {
        let expected = Unsupported::Paragraph {
            family: ProjectionFamily::Fields,
            kind: kind.to_owned(),
            paragraph: 0,
        };
        for result in [doc.save_native(&Default::default(), true), doc.save_docx()] {
            let Err(SessionSaveError::Unsupported(reason)) = result else {
                panic!("{kind} {case}: expected a paragraph refusal");
            };
            assert_eq!(reason, expected, "{case}");
        }
    }

    #[test]
    fn invalid_xml_and_symbol_insertions_keep_control_refusal() {
        let bytes = fixture("sdt", false).0;
        let unfiltered = |text: &str| {
            let doc = seeded(&bytes);
            doc.insert_text_observed(
                &EditCtx::local("", ""),
                Position::new("body", 1),
                text,
                FormatPolicy::Inherit,
                |_| {},
            )
            .unwrap();
            doc
        };
        assert!(unfiltered("X").save_docx().is_ok());
        for text in ["\u{1}", "\u{c}", "\u{fffe}", "\u{ffff}", "\u{f041}"] {
            assert_inline_refusal(&unfiltered(text), "sdt", &format!("{text:?}"));
        }
    }

    #[test]
    fn lexical_child_spans() {
        let xml = concat!(
            r#"<w:p a=">"><!-- <x/> --><w:pPr/>"#,
            "<?pi <w:r/> ?><w:r a='>'><w:rPr><w:b/></w:rPr><w:t>A</w:t></w:r>",
            "<![CDATA[<w:r/>]]><w:r/><w:sdt><w:sdtContent/></w:sdt></w:p>"
        );
        let mut cursor = start_tag_end(xml).unwrap();
        for i in 0..4 {
            let expected = s13::element_span(xml, &[i]).unwrap();
            assert_eq!(next_child_span(xml, &mut cursor), Some(expected));
        }
        assert_eq!(next_child_span(xml, &mut cursor), None);
    }

    #[test]
    fn empty_runs_scale_linearly() {
        let work = |count| {
            let empty = "<w:r><w:rPr/><w:t/></w:r>".repeat(count);
            let xml = format!("<w:p>{empty}<w:r><w:rPr/><w:t>Oryx</w:t></w:r><w:sdt/></w:p>");
            let insert = InlineInsertion {
                from: 0,
                text: "X".to_owned(),
            };
            INLINE_SPAN_BYTES.set(0);
            let sites = insert.text_sites(&xml, "sdt").unwrap();
            assert_eq!(sites, [xml.find("Oryx").unwrap()]);
            INLINE_SPAN_BYTES.get()
        };
        assert!(work(2_000) < 3 * work(1_000));
    }

    #[test]
    fn mismatched_separators_decline_before_reading_source() {
        let notes = ooxml_opc::rezip_parts(&crate::seed::fixture::principal_parts()).unwrap();
        let state = seeded(&notes).note_separator_state().unwrap().unwrap();
        for kind in ["sdt", "image"] {
            let doc = seeded(&fixture(kind, false).0);
            insert(&doc, 1);
            assert!(doc.save_inline_insertion(0, kind).is_some());
            doc.set_note_separator_state(Some(Arc::clone(&state)));
            SOURCE_PART_READS.set(0);
            INLINE_SPAN_BYTES.set(0);
            INLINE_PROJECTIONS.set(0);
            assert!(doc.save_inline_insertion(0, kind).is_none());
            assert_eq!(SOURCE_PART_READS.get(), 0);
            assert_eq!(INLINE_SPAN_BYTES.get(), 0);
            assert_eq!(INLINE_PROJECTIONS.get(), 0);
        }
    }

    #[test]
    fn inline_insertion_save_keeps_earlier_revision_numbers() {
        let doc = seeded(&fixture("sdt", false).0);
        insert(&doc, 1);
        let ledger = BTreeMap::from([(7, Some("earlier".to_owned()))]);
        let version = doc.version();
        {
            let mut saved = doc.saved_revision_ids.lock().unwrap();
            saved.ledger = ledger.clone();
            saved.held_version = Some(version);
        }
        assert!(doc.save_inline_insertion(0, "sdt").is_some());
        let saved = doc.saved_revision_ids.lock().unwrap();
        assert_eq!(saved.ledger, ledger);
        assert!(saved.held_version.is_none());
    }

    #[test]
    fn inline_save_work() {
        let control = inline_atom("sdt");
        let rich = control.replace("<w:text/>", "<w:richText/>");
        for (text, atom, projections, saves) in [
            ("O>ryx", &control, 0, 0),
            ("Oryx", &rich, 1, 0),
            ("O&gt;ryx", &control, 1, 1),
        ] {
            let doc = seeded(&inline_package(&format!("{}{atom}", run(text))));
            doc.insert_text(
                &EditCtx::local("", ""),
                Position::new("body", 1),
                "]]",
                FormatPolicy::Inherit,
            )
            .unwrap();
            INLINE_SPAN_BYTES.set(0);
            INLINE_PROJECTIONS.set(0);
            INLINE_RESEEDS.set(0);
            INLINE_REOPENS.set(0);
            let saved = doc.save_inline_insertion(0, "sdt");
            assert_eq!(saved.is_some(), saves == 1);
            assert!(INLINE_SPAN_BYTES.get() > 0);
            assert_eq!(INLINE_PROJECTIONS.get(), projections);
            assert_eq!(INLINE_RESEEDS.get(), saves);
            assert_eq!(INLINE_REOPENS.get(), saves);
        }
    }

    fn changed_atom_before_insertion(load: bool) {
        let content = r#"[{"kind":"text","text":"Plum","attrs":{}}]"#;
        for (kind, key, value) in [
            ("image", "width", Any::Number(192.0)),
            ("image", "alt", Any::from("Silver")),
            ("image", "hidden", Any::Bool(true)),
            ("sdt", "content", Any::from_json(content).unwrap()),
        ] {
            let (source, _) = fixture(kind, false);
            let doc = seeded(&source);
            let peer = EditingDoc::new(2);
            peer.apply_update_v1(&doc.encode_state_as_update_v1())
                .unwrap();
            peer.set_embed_attrs(
                &EditCtx::local("", ""),
                Position::new("body", 8),
                vec![(key.to_owned(), value.clone())],
            )
            .unwrap();
            if load {
                let state = peer.encode_state_as_update_v1();
                doc.load_state_v1(&state).unwrap();
            } else {
                let update = peer.encode_diff_v1(&doc.encode_state_vector_v1()).unwrap();
                doc.apply_update_v1(&update).unwrap();
            }
            insert(&doc, 1);
            let segments = doc.story_segments("body").unwrap();
            assert!(segments.iter().any(|segment| matches!(
                &segment.content,
                SegmentContent::OtherEmbed { payload, .. } if payload.get(key) == Some(&value)
            )));
            assert_inline_refusal(&doc, kind, key);
        }
    }

    #[test]
    fn peer_atom_changes_before_insertion_keep_refusal() {
        changed_atom_before_insertion(false);
    }

    #[test]
    fn loaded_atom_changes_before_insertion_keep_refusal() {
        changed_atom_before_insertion(true);
    }

    #[test]
    fn formatting_only_the_inline_atom_keeps_refusal() {
        let ctx = EditCtx::local("", "");
        for kind in ["image", "sdt"] {
            let source = inline_package(&format!("{}{}", run("OryxRed"), inline_atom(kind)));
            for key in ["bold", "hidden", "highlight", "runStyle"] {
                let doc = seeded(&source);
                insert(&doc, 1);
                let at = Position::new("body", 8);
                assert_eq!(doc.embed_kind(&at).unwrap().as_deref(), Some(kind));
                let mut delta = InlineFormatDelta::default();
                match key {
                    "bold" => delta.bold = Patch::Set(true),
                    "highlight" => delta.highlight = Patch::Set("yellow".to_owned()),
                    _ => {
                        let value = if key == "hidden" {
                            Any::Bool(true)
                        } else {
                            Any::from_json(r#"{"styleId":"Emphasis"}"#).unwrap()
                        };
                        delta.other.insert(key.to_owned(), Some(value));
                    }
                }
                doc.format_range(&ctx, StoryRange::new("body", 8, 9), &delta)
                    .unwrap();
                let segments = doc.story_segments("body").unwrap();
                assert!(segments.iter().any(|segment| {
                    matches!(segment.content, SegmentContent::OtherEmbed { .. })
                        && segment.attributes.contains_key(key)
                }));
                assert_inline_refusal(&doc, kind, key);
            }
        }
    }

    #[test]
    fn section_break_beside_control_keeps_refusal() {
        let doc = seeded(&fixture("sdt", false).0);
        insert(&doc, 1);
        doc.set_paragraph_attr("1A000001", "sectionBreakType", Any::from("nextPage"))
            .unwrap();
        assert_inline_refusal(&doc, "sdt", "sectionBreakType");
    }

    #[test]
    fn paragraph_mark_size_beside_control_keeps_refusal() {
        let mark = r#"<w:pPr><w:rPr><w:sz w:val="32"/></w:rPr></w:pPr>"#;
        let content = format!("{mark}{}{}", run("Oryx"), inline_atom("sdt"));
        let doc = seeded(&inline_package(&content));
        insert(&doc, 1);
        doc.set_paragraph_default_format(
            &EditCtx::local("", ""),
            &ParaSelector::One("1A000001".to_owned()),
            Some(&BTreeMap::from([(
                "fontSize".to_owned(),
                Any::Number(40.0),
            )])),
        )
        .unwrap();
        assert_inline_refusal(&doc, "sdt", "fontSize");
    }

    #[test]
    fn insertion_at_an_unmodelled_run_border_keeps_refusal() {
        let runs = concat!(
            "<w:r><w:t>A</w:t></w:r>",
            r#"<w:r><w:rPr><w:bdr w:val="single" w:sz="8"/></w:rPr><w:t>B</w:t></w:r>"#
        );
        let doc = seeded(&inline_package(&format!("{runs}{}", inline_atom("sdt"))));
        doc.insert_text(
            &EditCtx::local("", ""),
            Position::new("body", 1),
            "X ",
            FormatPolicy::Inherit,
        )
        .unwrap();
        assert_inline_refusal(&doc, "sdt", "run border");
    }

    #[test]
    fn underline_color_only_on_inserted_text_keeps_refusal() {
        let run = r#"<w:r><w:rPr><w:u w:val="single"/></w:rPr><w:t>Oryx</w:t></w:r>"#;
        let doc = seeded(&inline_package(&format!("{run}{}", inline_atom("sdt"))));
        insert(&doc, 1);
        let delta = InlineFormatDelta {
            underline: Patch::Set(crate::UnderlinePatch {
                style: Some("single".to_owned()),
                color: Some("FF0000".to_owned()),
            }),
            ..Default::default()
        };
        let ctx = EditCtx::local("", "");
        doc.format_range(&ctx, StoryRange::new("body", 1, 2), &delta)
            .unwrap();
        assert_inline_refusal(&doc, "sdt", "underline color");
    }

    #[test]
    fn insertion_between_a_picture_and_bordered_text_keeps_refusal() {
        let run = r#"<w:r><w:rPr><w:bdr w:val="single" w:sz="8"/></w:rPr><w:t>B</w:t></w:r>"#;
        let picture = inline_atom("image");
        for (case, content) in [
            ("leading picture", format!("{picture}{run}")),
            ("trailing picture", format!("{run}{picture}")),
        ] {
            let doc = seeded(&inline_package(&content));
            insert(&doc, 1);
            assert_inline_refusal(&doc, "image", case);
        }
    }

    #[test]
    fn insertion_next_to_a_bordered_control_run_keeps_refusal() {
        let control = inline_atom("sdt").replace(
            "<w:r>",
            r#"<w:r><w:rPr><w:bdr w:val="single" w:sz="8"/></w:rPr>"#,
        );
        let doc = seeded(&inline_package(&format!("{control}{}", run("B"))));
        insert(&doc, 1);
        assert_inline_refusal(&doc, "sdt", "control run border");
    }

    #[test]
    fn leading_space_after_many_empty_text_elements_keeps_refusal() {
        let empty = "<w:t/>".repeat(10_000);
        let run = format!("<w:r>{empty}<w:t>Oryx</w:t></w:r>");
        let doc = seeded(&inline_package(&format!("{run}{}", inline_atom("sdt"))));
        doc.insert_text(
            &EditCtx::local("", ""),
            Position::new("body", 0),
            " X",
            FormatPolicy::Inherit,
        )
        .unwrap();
        assert_inline_refusal(&doc, "sdt", "leading space after empty text elements");
    }

    #[test]
    fn insertion_verifier_counts_both_units_of_a_supplementary_symbol() {
        let original = concat!(
            "<w:p><w:r><w:t>&#x1F600;Oryx</w:t></w:r>",
            "<w:sdt><w:sdtPr><w:text/></w:sdtPr><w:sdtContent/></w:sdt></w:p>"
        );
        let insert = InlineInsertion {
            from: 3,
            text: "X".to_owned(),
        };
        let correct = original.replace("Oryx", "OXryx");
        let misplaced = original.replace("Oryx", "OrXyx");
        let candidates: Vec<_> = insert.candidates(original, 0, "sdt").unwrap().collect();
        assert!(candidates.contains(&correct));
        assert!(!candidates.contains(&misplaced));
    }

    #[test]
    fn stale_inline_projections_cannot_overwrite_projected_changes() {
        for (kind, change) in [
            ("sdt", "bold"),
            ("image", "bold"),
            ("image", "extent"),
            ("sdt", "content"),
        ] {
            let (source, _) = fixture(kind, false);
            let doc = seeded(&source);
            insert(&doc, 1);
            assert!(matches!(
                doc.save_native(&Default::default(), true),
                Err(SessionSaveError::Unsupported(Unsupported::Paragraph { kind: got, .. }))
                    if got == kind
            ));
            let (output, _, _) = doc
                .project_document_for_native_save(&Default::default())
                .unwrap();
            let mut projected = output.document.package;
            let index = doc.source_index().unwrap();
            let insertion = InlineInsertion {
                from: 1,
                text: "X".to_owned(),
            };
            let original = read_source_part(&source, index.body_part_path().unwrap()).unwrap();
            let original = String::from_utf8(original).unwrap();
            let save = |mut projected| {
                let candidates = insertion.candidates(&original, 0, kind).unwrap();
                normalize_inline_runs(&mut projected, 0, kind).unwrap();
                InlineInsertion::save(&index, 0, kind, projected, candidates)
            };
            assert!(save(projected.clone()).is_some());
            let BlockContent::Paragraph(p) = &mut projected.document.content[0] else {
                unreachable!()
            };
            let runs = &mut Arc::make_mut(p).content;
            let item = if change == "bold" {
                &mut runs[0]
            } else {
                runs.last_mut().unwrap()
            };
            match item {
                ParagraphContent::Inline(InlineNode::Run(run)) if change == "bold" => {
                    run.formatting.get_or_insert_default().bold = Some(true);
                }
                ParagraphContent::Inline(InlineNode::Run(run)) if change == "extent" => {
                    let RunContent::Drawing { image, .. } = &mut run.content[0] else {
                        unreachable!()
                    };
                    image.size.width += 9525.0;
                }
                ParagraphContent::Inline(InlineNode::InlineSdt(control)) => {
                    let InlineNode::Run(run) = &mut control.content[0] else {
                        unreachable!()
                    };
                    let RunContent::Text { text, .. } = &mut run.content[0] else {
                        unreachable!()
                    };
                    assert_eq!(text, "Violet");
                    *text = "Plum".to_owned();
                }
                _ => unreachable!(),
            }
            assert!(save(projected).is_none());
        }
    }

    /// Checks that the request route gives the result of the function it wraps.
    fn check_requests(doc: &EditingDoc, source: &[u8], case: &str) {
        let options = SessionSaveOptions::default();
        let expected = doc
            .save_docx_request_with_body_check(&options)
            .map(|saved| saved.map(|prepared| prepared.request))
            .map_err(|error| error.to_string());
        let actual = doc.save_docx_request(&options).map_err(|e| e.to_string());
        assert_eq!(actual, expected, "{case}");

        let index = doc.source_index().unwrap();
        let plan = doc.paragraph_save_plan();
        let output = doc.project_document(&Default::default()).unwrap();
        let mut request = package_request(
            output.document.package,
            save_determinism(&index, &options, false),
            save_options(&options),
        );
        request.paragraph_ids = Some(plan.into());
        let parts = ooxml_opc::unzip_parts(source).unwrap();
        let expected = write_docx_s13_parts_with_report(request.clone(), &parts, Some(source))
            .map(|(bytes, _)| bytes)
            .map_err(|error| error.to_string());
        let actual = docx_parse::write_docx_s13(request, source).map_err(|e| e.to_string());
        assert_eq!(actual, expected, "{case}");
    }

    fn check_native(doc: &EditingDoc, source: &[u8], atom: &str, single: bool, case: &str) {
        let expected = doc.save_native(&Default::default(), true);
        match (expected, doc.save_docx()) {
            (Ok(expected), Ok(saved)) => assert_eq!(saved.bytes, expected.bytes, "{case}"),
            (Err(SessionSaveError::Unsupported(a)), Err(SessionSaveError::Unsupported(b))) => {
                assert_eq!(a, b, "{case}");
            }
            (
                Err(SessionSaveError::Unsupported(Unsupported::Paragraph { kind, .. })),
                Ok(saved),
            ) => {
                assert!(single && matches!(kind.as_str(), "sdt" | "image"), "{case}");
                let expected = ooxml_opc::unzip_parts(source).unwrap();
                let mut actual = ooxml_opc::unzip_parts(&saved.bytes).unwrap();
                let index = expected
                    .iter()
                    .position(|(path, _)| path == "word/document.xml")
                    .unwrap();
                let xml = &mut actual[index].1;
                let text = std::str::from_utf8(xml).unwrap();
                assert!(text.contains(atom), "{case}");
                let from = expected[index]
                    .1
                    .iter()
                    .zip(xml.iter())
                    .take_while(|(a, b)| a == b)
                    .count();
                assert_eq!(xml.remove(from), b'X', "{case}");
                assert_eq!(actual, expected, "{case}");
                let reopened = seeded(&saved.bytes);
                let projected = |doc: &EditingDoc| {
                    let output = doc.project_document(&Default::default()).unwrap();
                    let mut package = output.document.package;
                    normalize_inline_runs(&mut package, 0, &kind).expect(case);
                    package.document.content
                };
                assert_eq!(projected(&reopened), projected(doc), "{case}");
            }
            (Err(a), Err(b)) => assert_eq!(a.to_string(), b.to_string(), "{case}"),
            (expected, actual) => panic!("{case}: {expected:?} vs {actual:?}"),
        }
    }

    #[test]
    fn inline_edit_logs_across_save_routes() {
        let ctx = EditCtx::local("", "");
        for kind in ["sdt", "image"] {
            for state in ["retained", "leading", "moved", "deleted"] {
                let (source, atom) = fixture(kind, state == "leading");
                for log in ["single", "twice", "format elsewhere"] {
                    for at in [0, 2, 4, 6, 8] {
                        for bold in [false, true] {
                            let case = format!("{kind} {state} {log} at {at} bold={bold}");
                            let doc = seeded(&source);
                            let offset = match state {
                                "leading" => 1,
                                "moved" => {
                                    doc.move_embed(
                                        &ctx,
                                        Position::new("body", 8),
                                        Position::new("body", 0),
                                    )
                                    .unwrap();
                                    1
                                }
                                "deleted" => {
                                    doc.delete_range(&ctx, StoryRange::new("body", 8, 9))
                                        .unwrap();
                                    0
                                }
                                _ => 0,
                            };
                            if bold == (at > 4) {
                                insert(&doc, at + offset);
                            } else {
                                let value = if bold {
                                    yrs::Any::Bool(true)
                                } else {
                                    yrs::Any::Null
                                };
                                let run = crate::ops::text::RunSlice {
                                    text: "X",
                                    overlay: &[("bold".to_owned(), value)],
                                };
                                doc.insert_runs(
                                    &ctx,
                                    Position::new("body", at + offset),
                                    &[run],
                                    FormatPolicy::Inherit,
                                )
                                .unwrap();
                            }
                            if log == "twice" {
                                insert(&doc, offset + 3);
                            } else if log == "format elsewhere" {
                                let start = offset + if at < 4 { 7 } else { 1 };
                                let delta = InlineFormatDelta {
                                    italic: Patch::Set(true),
                                    ..Default::default()
                                };
                                doc.format_range(
                                    &ctx,
                                    StoryRange::new("body", start, start + 1),
                                    &delta,
                                )
                                .unwrap();
                            }
                            let single = matches!(state, "retained" | "leading") && log == "single";
                            if single && at == 2 && !bold {
                                assert!(doc.save_docx().is_ok(), "{case}");
                            }
                            check_native(&doc, &source, &atom, single, &case);
                            check_requests(&doc, &source, &case);
                        }
                    }
                }
            }
        }
    }
}
