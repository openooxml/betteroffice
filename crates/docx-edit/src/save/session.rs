use std::cmp::Ordering::{Equal, Greater, Less};
use std::collections::{BTreeMap, BTreeSet};
use std::fmt;

use docx_parse::document::{DocumentBody, Section};
use docx_parse::inline::{InlineNode, RunContent};
use docx_parse::paragraph::{Paragraph, ParagraphContent};
use docx_parse::s9::{S9DocumentBodyWire, S9SectionWire};
use docx_parse::serializer::paragraph_ids::{S13TouchedPart, S13WholePart};
use docx_parse::serializer::{
    DroppedStructure, KeptParagraph, S13ParagraphId, S13ParagraphIds, S13PatchedPart,
    S13SaveOptions, S13SaveRequest, S13SpliceAnchor, S13SplicedPart, SerializerDeterminism,
    write_docx_s13_parts_with_report,
};
use docx_parse::xml::{ParseBudget, XmlElement, XmlNode};
use docx_parse::{BlockContent, S9DocumentWire, story_block_elements};
use sha2::{Digest, Sha256};

use super::parse_source_part;
use super::revision_ids::{RevisionIdsError, assign_projected_revision_ids};
use crate::identity::{
    ParagraphIdentities, ParagraphOrigin, ParagraphRef, ParagraphSavePlan, SpliceAnchor,
    SplicedPart,
};
use crate::projection::{ProjectionError, ProjectionFamily, ProjectionOutput};
use crate::{EditingDoc, SegmentContent};

const DEFAULT_NOW: &str = "1970-01-01T00:00:00.000Z";
const BODY_STORY: &str = "body";
const STORY_DEFERRALS_KEPT: [&str; 3] = ["sectionRanges", "rawBlock", "bookmarks"];
const RETAINED_SOURCE_KINDS: [&str; 4] = ["field", "tab", "break", "noteRef"];

/// How [`EditingDoc::save_docx_with_options`] stamps the package.
#[derive(Clone, Debug, PartialEq, Eq)]
pub struct SessionSaveOptions {
    /// The UTC ISO-8601 millisecond time the save writes as now.
    pub now: String,
    pub update_modified_date: bool,
    pub modified_by: Option<String>,
}

impl Default for SessionSaveOptions {
    fn default() -> Self {
        Self {
            now: DEFAULT_NOW.to_owned(),
            update_modified_date: false,
            modified_by: None,
        }
    }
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
        let index = self.source_index().ok_or(SessionSaveError::NoSource)?;
        let source = index.bytes();
        if self.unchanged_since_seeded()
            && !options.update_modified_date
            && options.modified_by.is_none()
        {
            return Ok(SessionSave {
                bytes: source.to_vec(),
                report: SessionSaveReport::default(),
            });
        }
        self.refuse_session_state()?;
        let identities = self.paragraph_identities();
        let plan = self.paragraph_save_plan();
        let body_part = body_part(&identities);
        let written = written_body_paragraphs(&plan, &body_part)?;
        let output = self.project_for_save()?;
        let keys = self.body_keys()?;
        refuse_deferrals(&output, &keys, &written)?;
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
        let original_parts = ooxml_opc::unzip_parts(&source).map_err(SessionSaveError::Write)?;
        let body_xml = original_parts.iter().find(|(path, _)| path == &body_part);
        let checked_part = plan.spliced_parts.iter().find(|part| {
            part.part == body_part
                && body_xml.is_some_and(|(_, xml)| {
                    ["<w:fldChar", "<w:ins", "<w:del", "<w:move"]
                        .into_iter()
                        .any(|tag| memchr::memmem::find(xml, tag.as_bytes()).is_some())
                })
                && !(part.changed.is_empty() && part.removed.is_empty() && part.inserted.is_empty())
        });
        let mut budget = ParseBudget::new(&index.parse_limits);
        let assigns_revision_ids = !output.session_revision_placeholders.is_empty();
        let parsed_body = if checked_part.is_some() || assigns_revision_ids {
            let (path, xml) = body_xml.ok_or_else(|| {
                SessionSaveError::Write(format!("missing source story part {body_part}"))
            })?;
            budget.record_source_ordinals();
            Some(
                parse_source_part(xml, path, &mut budget)
                    .map_err(|error| SessionSaveError::Write(error.to_string()))?,
            )
        } else {
            None
        };
        if let Some(part) = checked_part {
            refuse_source_rewrites(part, parsed_body.as_ref().expect("parsed body"), &keys)?;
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
            SerializerDeterminism {
                seed: format!("{:x}", Sha256::digest(&*source)),
                now: options.now.clone(),
            },
            S13SaveOptions {
                update_modified_date: options.update_modified_date,
                modified_by: options.modified_by.clone(),
            },
            plan.into(),
        )?;
        if assigns_revision_ids {
            assign_projected_revision_ids(
                &mut request,
                &session_revision_placeholders,
                &original_parts,
                &body_part,
                parsed_body.as_ref().expect("parsed body"),
                &mut budget,
            )?;
        }
        drop(parsed_body);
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

    fn refuse_session_state(&self) -> Result<(), Unsupported> {
        if self
            .list_comments()
            .map_or(true, |comments| !comments.is_empty())
        {
            return Err(Unsupported::Comments);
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
) -> Result<(), Unsupported> {
    for deferral in &output.deferred {
        if deferral.story_id != BODY_STORY {
            continue;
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

fn refuse_source_rewrites(
    part: &SplicedPart,
    source: &XmlElement,
    keys: &[String],
) -> Result<(), Unsupported> {
    let Some(body) = source.child("w", "body") else {
        return Ok(());
    };
    let mut edits: BTreeSet<_> = part
        .changed
        .iter()
        .chain(&part.removed)
        .map(|&ordinal| (ordinal, Equal))
        .collect();
    edits.extend(part.inserted.iter().map(|anchor| {
        let (ordinal, after) = anchor.position();
        (ordinal, if after { Greater } else { Less })
    }));
    let paragraph_index = |ordinal| {
        part.paragraphs
            .iter()
            .find(|(at, _)| *at == ordinal)
            .and_then(|(_, key)| keys.iter().position(|live| live == key))
            .unwrap_or_else(|| {
                story_block_elements(body)
                    .into_iter()
                    .filter_map(|(_, block)| block.paragraph_ordinal)
                    .take_while(|at| *at < ordinal)
                    .count()
            })
    };
    let field_error = |ordinal| Unsupported::Paragraph {
        family: ProjectionFamily::Fields,
        kind: "spanningField".to_owned(),
        paragraph: paragraph_index(ordinal),
    };
    let mut openings = Vec::new();
    let mut pending = vec![(body, "", "", None)];
    while let Some((node, parent, grandparent, ordinal)) = pending.pop() {
        let ordinal = node.paragraph_ordinal.or(ordinal);
        pending.extend(node.children.iter().rev().filter_map(|child| match child {
            XmlNode::Element(child) => Some((child, node.name.as_str(), parent, ordinal)),
            _ => None,
        }));
        let Some(ordinal) = ordinal else { continue };
        match node.name.as_str() {
            "w:fldChar" => match node.attribute(Some("w"), "fldCharType") {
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
            },
            "w:ins" | "w:del" | "w:moveFrom" | "w:moveTo"
                if edits.contains(&(ordinal, Equal))
                    && !rewritable_source_revision(node, parent, grandparent) =>
            {
                return Err(Unsupported::Paragraph {
                    family: ProjectionFamily::Markers,
                    kind: node.local_name().to_owned(),
                    paragraph: paragraph_index(ordinal),
                });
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

fn rewritable_source_revision(node: &XmlElement, parent: &str, grandparent: &str) -> bool {
    let whitespace = |child: &XmlNode| matches!(child, XmlNode::Text(text) if text.bytes().all(|byte| matches!(byte, b' ' | b'\t' | b'\r' | b'\n')));
    if node
        .attributes
        .keys()
        .any(|name| !matches!(name.as_str(), "w:id" | "w:author" | "w:date"))
        || !node
            .attributes
            .get("w:id")
            .and_then(|id| id.parse::<u64>().ok())
            .is_some_and(|id| id < 1 << 53)
        || !node
            .attributes
            .get("w:author")
            .is_some_and(|value| !value.is_empty() && value.trim() == value.as_str())
        || node
            .attributes
            .get("w:date")
            .is_some_and(|value| value.is_empty() || value.trim() != value.as_str())
    {
        return false;
    }
    if parent == "w:rPr" && grandparent == "w:pPr" {
        return matches!(node.name.as_str(), "w:ins" | "w:del")
            && node.children.iter().all(whitespace);
    }
    let text_tag = if matches!(node.name.as_str(), "w:del" | "w:moveFrom") {
        "w:delText"
    } else {
        "w:t"
    };
    parent == "w:p"
        && node.child_elements().next().is_some()
        && node.children.iter().all(|child| match child {
            XmlNode::Element(run) if run.name == "w:r" && run.attributes.is_empty() => {
                let mut children = run.child_elements();
                let Some(text) = children.next() else { return false };
                text.name == text_tag
                    && children.next().is_none()
                    && run.children.iter().all(|child| matches!(child, XmlNode::Element(_)) || whitespace(child))
                    && text.attributes.iter().all(|(name, value)| {
                        name == "xml:space" && matches!(value.as_str(), "default" | "preserve")
                    })
                    && !text.children.is_empty()
                    && text.children.iter().all(|child| matches!(child, XmlNode::Text(text) if !text.is_empty() && !text.contains(['\r', '\n'])))
            }
            _ => whitespace(child),
        })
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

fn save_request(
    document: S9DocumentWire,
    keys: &[String],
    synthetic: &BTreeSet<String>,
    ordinals: &BTreeMap<String, u32>,
    determinism: SerializerDeterminism,
    options: S13SaveOptions,
    paragraph_ids: S13ParagraphIds,
) -> Result<S13SaveRequest, SessionSaveError> {
    let package = document.package;
    let mut body = body_from_wire(package.document);
    let paragraphs = body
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
    body.content.retain_mut(|block| {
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
    Ok(S13SaveRequest {
        determinism,
        document: body,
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
        paragraph_ids: Some(paragraph_ids),
    })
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
