use std::collections::{BTreeMap, BTreeSet};
use std::fmt;

use docx_parse::document::{DocumentBody, Section};
use docx_parse::inline::{InlineNode, RunContent};
use docx_parse::paragraph::{Paragraph, ParagraphContent};
use docx_parse::s9::{S9DocumentBodyWire, S9PackageWire, S9SectionWire};
use docx_parse::serializer::paragraph_ids::{S13TouchedPart, S13WholePart};
use docx_parse::serializer::{
    DroppedStructure, KeptParagraph, S13ParagraphId, S13ParagraphIds, S13PatchedPart,
    S13SaveOptions, S13SaveRequest, S13SelectiveSave, S13SourceParagraphs, S13SpliceAnchor,
    S13SplicedPart, SerializerDeterminism, write_docx_s13_parts_with_report,
};
use docx_parse::{
    BlockContent, ParseBudget, ParseLimits, S9DocumentWire, XmlDocument, XmlElement, XmlNode,
    parse_xml,
};
use serde::{Deserialize, Serialize};
use sha2::{Digest, Sha256};

use super::revision_ids::{RevisionIdsError, assign_session_revision_ids};
use super::sections::json_equal;
use crate::compare::{Namespaces, is_revision, word_ids};
use crate::identity::{
    ParagraphIdentities, ParagraphOrigin, ParagraphRef, ParagraphSavePlan, SourceIndex,
    SpliceAnchor, SplicedPart,
};
use crate::projection::{
    ProjectionError, ProjectionFamily, ProjectionInput, ProjectionOutput, ProjectionRevisionIds,
};
use crate::{EditingDoc, SegmentContent};

const DEFAULT_NOW: &str = "1970-01-01T00:00:00.000Z";
const BODY_STORY: &str = "body";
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
    /// A body part the save would have to write whole rather than splice.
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
    /// Header, footer, note or section metadata a host wrote outside the stories.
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
            paragraph_patches: part.paragraph_patches,
            legacy_paragraphs: part.legacy_paragraphs,
            table_patches: part.table_patches,
            format_only: part.format_only,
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
                .map(|(part, touched)| S13TouchedPart { part, touched })
                .collect(),
        }
    }
}

impl EditingDoc {
    /// Saves the session as DOCX bytes over its source package; see [`Self::save_docx_with_options`].
    pub fn save_docx(&self) -> Result<SessionSave, SessionSaveError> {
        self.save_docx_with_options(&SessionSaveOptions::default())
    }

    /// Saves the session over its source package: unchanged parts and paragraphs keep their
    /// source bytes, edited body paragraphs are spliced in, and an unedited session returns them.
    pub fn save_docx_with_options(
        &self,
        options: &SessionSaveOptions,
    ) -> Result<SessionSave, SessionSaveError> {
        let source = self.source_index().ok_or(SessionSaveError::NoSource)?;
        let source = source.bytes();
        let Some(request) = self.save_docx_request(options)? else {
            return Ok(SessionSave {
                bytes: source.to_vec(),
                report: SessionSaveReport::default(),
            });
        };
        let original_parts = ooxml_opc::unzip_parts(&source).map_err(SessionSaveError::Write)?;
        let (bytes, report) =
            write_docx_s13_parts_with_report(request, &original_parts, Some(&source))
                .map_err(|error| SessionSaveError::Write(error.to_string()))?;
        let changed_parts = changed_parts(&original_parts, &bytes)?;
        Ok(SessionSave {
            bytes,
            report: SessionSaveReport {
                changed_parts,
                kept_unchanged: report.kept_unchanged,
                kept_paragraphs: report.kept_paragraphs,
                structure_dropped: report.structure_dropped,
            },
        })
    }

    /// The package write [`Self::save_docx_with_options`] makes over the source parts; `None`
    /// when it returns the source bytes.
    // Used by betteroffice-docx; not part of the stable API.
    #[doc(hidden)]
    pub fn save_docx_request(
        &self,
        options: &SessionSaveOptions,
    ) -> Result<Option<S13SaveRequest>, SessionSaveError> {
        let source = self.source_index().ok_or(SessionSaveError::NoSource)?;
        let unchanged = self.unchanged_since_seeded()
            && !options.update_modified_date
            && options.modified_by.is_none();
        let determinism = SerializerDeterminism {
            seed: options.seed.clone().unwrap_or_else(|| {
                if unchanged {
                    source.package_digest().to_owned()
                } else {
                    crate::seed::package_digest(&source.bytes())
                }
            }),
            now: options.now.clone(),
        };
        determinism
            .validate()
            .map_err(|error| SessionSaveError::Write(error.to_string()))?;
        if options.source_paragraphs.is_some() || !options.revision_ids.is_empty() {
            let part = source.body_part_path().ok_or_else(|| {
                SessionSaveError::Write("the source package has no main document part".to_owned())
            })?;
            let package = ooxml_opc::RetainedPackage::from_bytes(source.bytes())
                .map_err(SessionSaveError::Write)?;
            let ordinals = validate_source_options(&package, &source, part, options)?;
            if let Some(sources) = &options.source_paragraphs {
                self.refuse_comment_edits(true)?;
                if unchanged {
                    return Ok(None);
                }
                return self
                    .source_paragraphs_request(
                        options,
                        sources,
                        &ordinals,
                        &source,
                        part,
                        determinism,
                    )
                    .map(Some);
            }
        }
        if unchanged {
            return Ok(None);
        }
        self.refuse_comment_edits(false)?;
        self.refuse_session_state()?;
        let identities = self.paragraph_identities();
        let plan = self.paragraph_save_plan();
        let body_part = body_part(&identities);
        let written = written_body_paragraphs(&plan, &body_part)?;
        let output = self.project_document(&projection_input(options, None))?;
        let keys = self.body_keys()?;
        refuse_deferrals(&output, &keys, &written, false)?;
        refuse_spanning_fields(&output, &keys, &written)?;
        if !output.created_list_sites.is_empty() {
            return Err(Unsupported::CreatedLists.into());
        }
        if written.spliced
            && written.inserted
                > keys
                    .iter()
                    .filter(|key| !written.seeded.contains(*key))
                    .count()
        {
            return Err(Unsupported::NestedParagraph.into());
        }
        let top_level = |key: &String| keys.iter().any(|body| body == key);
        if !written.changed.iter().all(top_level)
            || (!written.removed.is_empty()
                && !written.removed.is_subset(&self.seeded_ordinals(BODY_STORY)))
        {
            return Err(Unsupported::NestedParagraph.into());
        }
        let synthetic = synthetic_keys(&identities);
        let ordinals: BTreeMap<String, u32> = plan
            .spliced_parts
            .iter()
            .flat_map(|part| part.paragraphs.iter())
            .map(|(ordinal, key)| (key.clone(), *ordinal))
            .collect();
        let ProjectionOutput {
            document,
            session_revision_placeholders,
            ..
        } = output;
        let mut request = save_request(
            document,
            &keys,
            &synthetic,
            &ordinals,
            determinism,
            save_options(options),
            plan.into(),
        )?;
        assign_session_revision_ids(&mut request, &session_revision_placeholders)
            .map_err(SessionSaveError::RevisionIds)?;
        Ok(Some(request))
    }

    /// A write of only the main-document paragraphs `sources` addresses, each from its body
    /// block in the projection; every other byte keeps the source.
    fn source_paragraphs_request(
        &self,
        options: &SessionSaveOptions,
        sources: &S13SourceParagraphs,
        source_ordinals: &[Option<u32>],
        source_index: &SourceIndex,
        part: &str,
        determinism: SerializerDeterminism,
    ) -> Result<S13SaveRequest, SessionSaveError> {
        self.refuse_session_state()?;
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
        let written = WrittenParagraphs {
            spliced: true,
            seeded: keys.iter().cloned().collect(),
            changed: keys
                .iter()
                .filter(|key| selected.contains(&ordinals.get(key.as_str()).copied()))
                .cloned()
                .collect(),
            ..WrittenParagraphs::default()
        };
        if !self.matches_selective_save_seed(source_index, &written.changed) {
            return Err(SessionSaveError::Write(
                "the live document has changes outside the selected paragraph runs".to_owned(),
            ));
        }
        let output = self.project_document(&projection_input(
            options,
            Some(BTreeSet::from([BODY_STORY.to_owned()])),
        ))?;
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
        assign_session_revision_ids(&mut request, &session_revision_placeholders)
            .map_err(SessionSaveError::RevisionIds)?;
        Ok(request)
    }

    fn refuse_comment_edits(&self, selective: bool) -> Result<(), Unsupported> {
        let comments = self.list_comments().map_err(|_| Unsupported::Comments)?;
        if selective && let Some(source) = self.source_metadata() {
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

    fn refuse_session_state(&self) -> Result<(), Unsupported> {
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

fn validate_source_options(
    package: &ooxml_opc::RetainedPackage,
    source: &SourceIndex,
    part: &str,
    options: &SessionSaveOptions,
) -> Result<Vec<Option<u32>>, SessionSaveError> {
    let (bytes, document) = read_source_xml(package, part)?;
    let root = document.root().ok_or_else(|| {
        SessionSaveError::Write("the main document part has no root element".to_owned())
    })?;
    let mut mapped = BTreeSet::new();
    for ids in options.revision_ids.values() {
        let deletion = ids.deletion.filter(|&id| Some(id) != ids.insertion);
        for id in [ids.insertion, deletion].into_iter().flatten() {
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
            let (_, document) = read_source_xml(package, path)?;
            if let Some(root) = document.root() {
                refuse_mapped_id_collision(root, &mapped, true)?;
            }
        }
    }
    let Some(sources) = &options.source_paragraphs else {
        return Ok(Vec::new());
    };
    if !format!("{:x}", Sha256::digest(&bytes)).eq_ignore_ascii_case(&sources.part_sha256) {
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
    let blocks = docx_parse::story_block_elements(body);
    let mut selected = BTreeSet::new();
    for source in &sources.paragraphs {
        let valid = blocks.get(source.block).is_some_and(|(path, element)| {
            source.path.split_first() == Some((&body_index, path.as_slice()))
                && element.paragraph_ordinal.is_some()
        });
        if !valid || !selected.insert(source.block) {
            return Err(SessionSaveError::Write(format!(
                "body block {} is not a unique paragraph at the addressed path",
                source.block
            )));
        }
    }
    Ok(blocks
        .iter()
        .map(|(_, element)| element.paragraph_ordinal)
        .collect())
}

fn read_source_xml(
    package: &ooxml_opc::RetainedPackage,
    part: &str,
) -> Result<(Vec<u8>, XmlDocument), SessionSaveError> {
    let index = package
        .parts()
        .position(|(name, _)| name.eq_ignore_ascii_case(part))
        .ok_or_else(|| SessionSaveError::Write(format!("the source package has no {part}")))?;
    let bytes = package.read(index).map_err(SessionSaveError::Write)?;
    let limits = ParseLimits::default();
    let document = parse_xml(&bytes, part, &mut ParseBudget::new(&limits))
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

/// The body paragraphs a save writes from the projection rather than as source bytes.
#[derive(Default)]
struct WrittenParagraphs {
    spliced: bool,
    seeded: BTreeSet<String>,
    changed: BTreeSet<String>,
    inserted: usize,
    removed: BTreeSet<u32>,
}

impl WrittenParagraphs {
    fn writes(&self, key: &str) -> bool {
        self.spliced && (self.changed.contains(key) || !self.seeded.contains(key))
    }
}

fn written_body_paragraphs(
    plan: &ParagraphSavePlan,
    body_part: &str,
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
    if let Some((part, _)) = plan.touched_parts.iter().find(|(part, _)| {
        !plan
            .spliced_parts
            .iter()
            .any(|spliced| &spliced.part == part)
    }) {
        return Err(if part == body_part {
            Unsupported::WholePart { part: part.clone() }
        } else {
            Unsupported::Part { part: part.clone() }
        });
    }
    let mut written = WrittenParagraphs::default();
    let mut planned = plan.patched_parts.iter().any(|(part, _)| part == body_part);
    for part in &plan.spliced_parts {
        let edited = !part.changed.is_empty()
            || !part.inserted.is_empty()
            || !part.removed.is_empty()
            || !part.paragraph_patches.is_empty()
            || !part.legacy_paragraphs.is_empty()
            || !part.table_patches.is_empty();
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
        for (ordinal, key) in &part.paragraphs {
            written.seeded.insert(key.clone());
            if changed.contains(ordinal) {
                written.changed.insert(key.clone());
            }
        }
        written.inserted += part.inserted.len();
        written.removed.extend(&part.removed);
    }
    if !planned {
        return Err(Unsupported::WholePart {
            part: body_part.to_owned(),
        });
    }
    Ok(written)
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
                if written.writes(key) {
                    return Err(if deferral.kind == "sectionRanges" {
                        Unsupported::Sections
                    } else {
                        Unsupported::Paragraph {
                            family: deferral.family,
                            kind: deferral.kind.clone(),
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
    ordinals: &BTreeMap<String, u32>,
    determinism: SerializerDeterminism,
    options: S13SaveOptions,
    paragraph_ids: S13ParagraphIds,
) -> Result<S13SaveRequest, SessionSaveError> {
    let mut request = package_request(document.package, determinism, options);
    let paragraphs = request
        .document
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
    request.document.content.retain_mut(|block| {
        let BlockContent::Paragraph(paragraph) = block else {
            return true;
        };
        let key = keys.next().expect("one session key per body paragraph");
        if synthetic.contains(key) && only_breaks(paragraph) {
            return false;
        }
        if let Some(&ordinal) = ordinals.get(key)
            && paragraph.source_ordinal != Some(ordinal)
        {
            std::sync::Arc::make_mut(paragraph).source_ordinal = Some(ordinal);
        }
        true
    });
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

fn changed_parts(
    original: &[(String, Vec<u8>)],
    saved: &[u8],
) -> Result<Vec<String>, SessionSaveError> {
    let saved: BTreeMap<String, Vec<u8>> = ooxml_opc::unzip_parts(saved)
        .map_err(SessionSaveError::Write)?
        .into_iter()
        .collect();
    let original: BTreeMap<&str, &[u8]> = original
        .iter()
        .map(|(name, bytes)| (name.as_str(), bytes.as_slice()))
        .collect();
    let names: BTreeSet<&str> = original
        .keys()
        .copied()
        .chain(saved.keys().map(String::as_str))
        .collect();
    Ok(names
        .into_iter()
        .filter(|name| original.get(name).copied() != saved.get(*name).map(Vec::as_slice))
        .map(str::to_owned)
        .collect())
}
