use std::borrow::Cow;
use std::collections::{BTreeMap, BTreeSet};
use std::sync::Arc;
use std::sync::atomic::{AtomicU64, Ordering};

use docx_edit::save::session::{SessionSaveError, SessionSaveOptions, Unsupported};
use docx_edit::structured::Anchor;
use docx_edit::{
    ChangeTarget, DocumentVersion, EditApplication, EditCtx, EditError, EditFailure,
    EditFailureCode, EditOperation, EditRefusal, EditRequest, EditTarget, EditValidation,
    EditingDoc, ParagraphIdentities, ParagraphIdentity, ParagraphRef, ParagraphTarget, Receipt,
    ResolvedControl, SearchScope, TextRange, TextTarget, UndoSession,
    seed_from_docx_with_generation_and_limits,
};
use docx_parse::block::BlockContent;
use docx_parse::document::DocumentBody;
use docx_parse::header_footer::HeaderFooter;
use docx_parse::inline::{InlineNode, Run, StructuredFieldContent};
use docx_parse::notes::Note;
use docx_parse::paragraph::{Paragraph, ParagraphContent, TrackedInline};
use docx_parse::paragraph_identity::{
    ParagraphOccurrence, paragraph_occurrences, patch_paragraph_ids,
};
use docx_parse::relationships::{
    Relationship, TargetMode, relationship_types, resolve_relative_path,
};
use docx_parse::serializer::s13::element_span;
use docx_parse::serializer::xml_writer::js_number;
use docx_parse::serializer::{
    S13ParagraphId, S13ParagraphIds, S13SaveRequest, S13SpliceAnchor,
    write_docx_s13_parts_with_report,
};
use docx_parse::xml::{ParseBudget, ParseLimits, XmlElement, local_name, parse_xml};
use sha2::{Digest, Sha256};

use super::{
    Dirty, Document, Locator, SAVE_SEED_MAX_INFLATED_BYTES, SAVE_SEED_MAX_PARAGRAPHS, SavedFields,
    body_part, collect_paragraphs, part_path, plain_run_template, story_paragraph_range,
    visit_paragraphs_mut,
};
use crate::{DocumentModel, Error, Result};

static OPENED: AtomicU64 = AtomicU64::new(0);

/// A version-token nonce no other document opened by this process shares.
pub(super) fn version_nonce(seed: &str) -> u64 {
    let digest = u64::from_str_radix(&seed[..16], 16).unwrap_or_default();
    digest ^ OPENED.fetch_add(1, Ordering::Relaxed).rotate_left(32)
}

/// An edit run on the editing session.
#[cfg_attr(test, derive(Clone))]
enum SessionOp<'a> {
    Batch(Cow<'a, EditRequest>),
    Accept(ChangeTarget),
    Reject(ChangeTarget),
    Replace {
        story: String,
        key: String,
        text: String,
        context: EditCtx,
    },
}

/// The editing session of a document's current state.
struct Replica {
    doc: EditingDoc,
    undo: UndoSession,
    /// The state digest and vector of the seeded source.
    base: Vec<u8>,
    aliases: BTreeMap<String, BTreeMap<String, String>>,
    model_ids: ModelIds,
}

impl Replica {
    fn request(&self, request: &EditRequest) -> EditRequest {
        let mut request = request.clone();
        request.expect_version = self.doc.version();
        if self.aliases.is_empty() {
            return request;
        }
        let translate = |story: &str, id: &mut String| {
            if let Some(key) = self
                .aliases
                .get(story)
                .and_then(|keys| keys.get(id.as_str()))
            {
                id.clone_from(key);
            }
        };
        for step in &mut request.steps {
            match &mut step.operation {
                EditOperation::InsertText { target, .. }
                | EditOperation::ReplaceText { target, .. }
                | EditOperation::DeleteText { target }
                | EditOperation::FormatText { target, .. } => match target {
                    TextTarget::Paragraph(target)
                    | TextTarget::Search {
                        within: SearchScope::Paragraph(target),
                        ..
                    } => translate(&target.story, &mut target.para_id),
                    TextTarget::Range(range) => {
                        translate(&range.story, &mut range.start.para_id);
                        translate(&range.story, &mut range.end.para_id);
                    }
                    _ => {}
                },
                EditOperation::InsertParagraphs { target, .. }
                | EditOperation::SetParagraphStyle { target, .. }
                | EditOperation::InsertSectionBreakAfter { target, .. } => {
                    translate(&target.story, &mut target.para_id);
                }
                EditOperation::DeleteParagraphs {
                    story,
                    first_para_id,
                    last_para_id,
                } => {
                    translate(story, first_para_id);
                    translate(story, last_para_id);
                }
                _ => {}
            }
        }
        request
    }

    fn run(&self, op: &SessionOp<'_>) -> Result<Outcome> {
        #[cfg(test)]
        tests::count_run();
        Ok(match op {
            SessionOp::Batch(request) => self.apply_batch(&self.request(request))?,
            SessionOp::Accept(target) => {
                Outcome::Resolved(self.doc.accept_change(&resolve_context(), target)?)
            }
            SessionOp::Reject(target) => {
                Outcome::Resolved(self.doc.reject_change(&resolve_context(), target)?)
            }
            SessionOp::Replace {
                story,
                key,
                text,
                context,
            } => {
                let range = story_paragraph_range(&self.doc, story, key)?
                    .ok_or_else(|| Error::ParagraphNotFound(key.clone()))?;
                Outcome::Resolved(self.doc.replace_range(context, range, text)?)
            }
        })
    }

    fn apply_batch(&self, request: &EditRequest) -> Result<Outcome> {
        Ok(match self.doc.apply_edits(request, &self.undo)? {
            Ok(application) if application.applied => Outcome::Applied(application),
            Ok(application) => Outcome::Unchanged(application),
            Err(refusal) => Outcome::Refused(refusal),
        })
    }
}

#[cfg_attr(test, derive(Debug))]
enum Outcome {
    Applied(EditApplication),
    Unchanged(EditApplication),
    Refused(EditRefusal),
    Resolved(Receipt),
}

#[derive(Default)]
struct ModelIds(BTreeMap<String, BTreeMap<String, Option<String>>>);

impl ModelIds {
    fn translate(&self, story: &str, id: &mut String) -> Result<()> {
        if let Some(Some(model_id)) = self.0.get(story).and_then(|ids| ids.get(id.as_str())) {
            id.clone_from(model_id);
        }
        Ok(())
    }

    fn paragraph(&self, target: &mut ParagraphTarget) -> Result<()> {
        self.translate(&target.story, &mut target.para_id)
    }

    fn range(&self, range: &mut TextRange) -> Result<()> {
        self.translate(&range.story, &mut range.start.para_id)?;
        self.translate(&range.story, &mut range.end.para_id)
    }

    fn target(&self, target: &mut EditTarget) -> Result<()> {
        match target {
            EditTarget::Paragraph(target)
            | EditTarget::Search {
                within: SearchScope::Paragraph(target),
                ..
            } => self.paragraph(target),
            EditTarget::Range(range) => self.range(range),
            EditTarget::Paragraphs {
                story,
                first_para_id,
                last_para_id,
            } => {
                self.translate(story, first_para_id)?;
                self.translate(story, last_para_id)
            }
            _ => Ok(()),
        }
    }

    fn control(&self, control: &mut Option<ResolvedControl>) -> Result<()> {
        match control.as_mut().map(|control| &mut control.anchor) {
            Some(Anchor::Paragraph { story, para_id }) => self.translate(story, para_id),
            Some(Anchor::Range(range)) => self.range(range),
            _ => Ok(()),
        }
    }

    fn failure(&self, failure: &mut EditFailure) -> Result<()> {
        if let Some(target) = failure.target.as_deref_mut() {
            self.target(target)?;
        }
        Ok(())
    }

    fn outcome(&self, outcome: &mut Outcome, request: &EditRequest) -> Result<()> {
        let application = match outcome {
            Outcome::Applied(application) | Outcome::Unchanged(application) => application,
            Outcome::Refused(refusal) => return self.failure(&mut refusal.failure),
            Outcome::Resolved(_) => return Ok(()),
        };
        for receipt in &mut application.receipts {
            if let Some(range) = &mut receipt.range {
                self.range(range)?;
            }
            for paragraph in receipt
                .new_paragraphs
                .iter_mut()
                .chain(&mut receipt.removed_paragraphs)
            {
                self.paragraph(paragraph)?;
            }
            if let EditOperation::FormatText { target, .. } =
                &request.steps[receipt.step_index as usize].operation
            {
                let story = match target {
                    TextTarget::Paragraph(target)
                    | TextTarget::Search {
                        within: SearchScope::Paragraph(target),
                        ..
                    } => Some(target.story.as_str()),
                    TextTarget::Search {
                        within: SearchScope::Story { story },
                        ..
                    } => Some(story.as_str()),
                    TextTarget::Range(range) => Some(range.story.as_str()),
                    _ => None,
                };
                if let Some(story) = story {
                    for skipped in &mut receipt.skipped {
                        self.translate(story, &mut skipped.para_id)?;
                    }
                }
            }
            self.control(&mut receipt.control)?;
        }
        Ok(())
    }
}

struct PreparedSave {
    request: S13SaveRequest,
    authored_ids: BTreeMap<usize, (String, String)>,
}

fn resolve_context() -> EditCtx {
    EditCtx::local(String::new(), String::new())
}

impl Document {
    /// The optimistic-concurrency token of the current state. It changes with every edit and
    /// every [`Document::model_mut`] borrow; compare for equality only.
    pub fn version(&self) -> DocumentVersion {
        DocumentVersion::from(format!("{:016x}-{}", self.version_nonce, self.generation))
    }

    /// Checks `request` as [`Document::apply_edits`] would, saving included, without
    /// changing the document.
    pub fn validate_edits(
        &self,
        request: &EditRequest,
    ) -> Result<std::result::Result<EditValidation, EditRefusal>> {
        if let Some(refusal) = self.batch_refusal(request)? {
            return Ok(Err(refusal));
        }
        docx_parse::nesting::with_nesting_stack(self.nesting_depth, || {
            let mut replica = self.replica(1)?;
            let session_request = replica.request(request);
            let mut validation = match replica.doc.validate_edits(&session_request)? {
                Ok(validation) => validation,
                Err(mut refusal) => {
                    replica.model_ids.failure(&mut refusal.failure)?;
                    return Ok(Err(self.refusal(refusal.failure)));
                }
            };
            validation.base_version = self.version();
            if validation.would_apply {
                let mut outcome = replica.apply_batch(&session_request)?;
                if let Outcome::Refused(mut refusal) = outcome {
                    replica.model_ids.failure(&mut refusal.failure)?;
                    return Ok(Err(self.refusal(refusal.failure)));
                }
                if self.prepare_session_save(&replica.doc, &[])?.is_some() {
                    replica.doc.checkpoint(&replica.base)?;
                    self.record_paragraph_ids(&replica.doc, &mut replica.model_ids)?;
                }
                replica.model_ids.outcome(&mut outcome, request)?;
            }
            for preview in &mut validation.previews {
                replica.model_ids.target(&mut preview.target)?;
                replica.model_ids.control(&mut preview.control)?;
            }
            Ok(Ok(validation))
        })
    }

    /// Applies every step of `request` or none, through the editing session. A step in
    /// suggesting mode records an attributed tracked change. A batch the save cannot write is
    /// refused with [`Error::SessionSave`] and changes nothing.
    pub fn apply_edits(
        &mut self,
        request: &EditRequest,
    ) -> Result<std::result::Result<EditApplication, EditRefusal>> {
        if let Some(refusal) = self.batch_refusal(request)? {
            return Ok(Err(refusal));
        }
        let base_version = self.version();
        match self.commit(1, true, |_, _| Ok(SessionOp::Batch(Cow::Borrowed(request))))? {
            Outcome::Applied(mut application) => {
                application.base_version = base_version;
                application.version = self.version();
                Ok(Ok(application))
            }
            Outcome::Unchanged(mut application) => {
                application.base_version = base_version.clone();
                application.version = base_version;
                Ok(Ok(application))
            }
            Outcome::Refused(refusal) => Ok(Err(self.refusal(refusal.failure))),
            Outcome::Resolved(_) => unreachable!("a batch is applied, unchanged or refused"),
        }
    }

    /// Accepts the tracked changes `target` names, source revisions and session suggestions alike.
    pub fn accept_change(&mut self, target: &ChangeTarget) -> Result<Receipt> {
        self.resolve(1, |_, _| Ok(SessionOp::Accept(target.clone())))
    }

    /// Rejects the tracked changes `target` names; see [`Document::accept_change`].
    pub fn reject_change(&mut self, target: &ChangeTarget) -> Result<Receipt> {
        self.resolve(1, |_, _| Ok(SessionOp::Reject(target.clone())))
    }

    fn resolve(
        &mut self,
        client_id: u64,
        op: impl FnOnce(&Self, &EditingDoc) -> Result<SessionOp<'static>>,
    ) -> Result<Receipt> {
        match self.commit(client_id, false, op)? {
            Outcome::Resolved(receipt) => Ok(receipt),
            _ => unreachable!("a resolve returns its receipt"),
        }
    }

    /// Replaces the located paragraph's text through the editing session. An ID the model lacks
    /// is taken as a session paragraph key.
    pub(super) fn replace_in_session(
        &mut self,
        locator: Locator<'_>,
        label: &str,
        text: &str,
        client_id: u64,
        context: &EditCtx,
    ) -> Result<Receipt> {
        let unsupported = || Error::UnsupportedParagraphEdit(label.to_owned());
        let target = match (self.unique_located(locator, label), locator) {
            (Ok(paragraph), _) => {
                plain_run_template(paragraph).ok_or_else(unsupported)?;
                match (paragraph.source_ordinal, &paragraph.para_id) {
                    (Some(ordinal), _) => SessionTarget::Ordinal(ordinal),
                    (None, Some(para_id)) => SessionTarget::ParaId(para_id.clone()),
                    (None, None) => return Err(unsupported()),
                }
            }
            (Err(Error::ParagraphNotFound(_)), Locator::Id(key)) => SessionTarget::Key(key),
            (Err(error), _) => return Err(error),
        };
        self.resolve(client_id, |document, session| {
            let identity = target
                .find(&session.paragraph_identities())
                .ok_or_else(|| Error::ParagraphNotFound(label.to_owned()))?;
            if matches!(target, SessionTarget::Key(_)) {
                let para_id = identity
                    .ooxml_para_id
                    .as_ref()
                    .ok_or_else(|| Error::ParagraphNotFound(label.to_owned()))?;
                let locator = identity
                    .source
                    .as_ref()
                    .map_or(Locator::Id(para_id), |source| {
                        Locator::Ordinal(source.paragraph_ordinal)
                    });
                let paragraph = document.unique_located(locator, label)?;
                if paragraph.para_id.is_none() {
                    return Err(Error::ParagraphNotFound(label.to_owned()));
                }
                plain_run_template(paragraph).ok_or_else(unsupported)?;
            }
            let ParagraphRef::Session { story, para_id } = identity.paragraph else {
                return Err(Error::ParagraphNotFound(label.to_owned()));
            };
            Ok(SessionOp::Replace {
                story,
                key: para_id,
                text: text.to_owned(),
                context: context.clone(),
            })
        })
    }

    /// Runs the op `op` builds on the session of the current state and adopts the result only
    /// when it changed the session and the session save can write it.
    fn commit<'a>(
        &mut self,
        client_id: u64,
        report_model_ids: bool,
        op: impl FnOnce(&Self, &EditingDoc) -> Result<SessionOp<'a>>,
    ) -> Result<Outcome> {
        docx_parse::nesting::with_nesting_stack(self.nesting_depth, || {
            let mut replica = self.replica(client_id)?;
            let op = op(self, &replica.doc)?;
            let before = replica.doc.version();
            let mut outcome = replica.run(&op)?;
            let prepared = if matches!(outcome, Outcome::Refused(_) | Outcome::Unchanged(_))
                || replica.doc.version() == before
            {
                None
            } else {
                let resolved = match (&op, &outcome) {
                    (SessionOp::Accept(_) | SessionOp::Reject(_), Outcome::Resolved(receipt)) => {
                        receipt.revision_ids.as_slice()
                    }
                    _ => &[],
                };
                self.prepare_session_save(&replica.doc, resolved)?
            };
            if report_model_ids && let SessionOp::Batch(batch) = &op {
                if prepared.is_some() {
                    self.record_paragraph_ids(&replica.doc, &mut replica.model_ids)?;
                }
                replica.model_ids.outcome(&mut outcome, batch)?;
            }
            let Some(PreparedSave {
                request,
                authored_ids,
            }) = prepared
            else {
                return Ok(outcome);
            };
            let checkpoint = replica.doc.checkpoint(&replica.base)?;
            self.authored_ids = authored_ids;
            let model = &mut self.model;
            model.body = request.document;
            model.headers = request.header_entries;
            model.footers = request.footer_entries;
            model.footnotes = request.footnotes;
            model.endnotes = request.endnotes;
            model.footnote_separators = request.footnote_separators;
            model.endnote_separators = request.endnote_separators;
            model.relationships = request.relationship_entries;
            if let Some(numbering) = request.numbering {
                model.numbering = numbering;
            }
            self.session_plan = request.paragraph_ids;
            self.session_checkpoint = Some((checkpoint, replica.base));
            self.session_edits = Vec::new();
            self.dirty = Dirty::Session;
            self.generation += 1;
            Ok(outcome)
        })
    }

    fn prepare_session_save(
        &self,
        session: &EditingDoc,
        resolved: &[String],
    ) -> Result<Option<PreparedSave>> {
        let Some(mut request) = session
            .save_docx_request(&SessionSaveOptions::default())
            .map_err(Error::SessionSave)?
        else {
            return Ok(None);
        };
        let source = self.session_source_body()?;
        let identities = session.paragraph_identities();
        let body_part = body_part(&identities);
        request.document = keep_source_blocks(
            request.document,
            request.paragraph_ids.as_ref(),
            &body_part,
            source,
        );
        let authored_ids = self.adopt_paragraph_ids(
            &mut request.document,
            &mut request.paragraph_ids,
            &body_part,
        )?;
        let mut write_request = request.clone();
        write_request.document = Self::with_authored_ids(write_request.document, &authored_ids);
        write_request
            .numbering
            .get_or_insert_with(|| self.model.numbering.clone());
        let revisions =
            RevisionWrites::new(source, &self.model.body, &write_request.document, resolved)
                .ok_or_else(|| {
                    Error::SessionSave(
                        Unsupported::WholePart {
                            part: body_part.clone(),
                        }
                        .into(),
                    )
                })?;
        let auxiliary_revisions = auxiliary_revision_writes(
            &body_part,
            self.session_baseline
                .as_ref()
                .ok_or(Error::SessionConflict)?,
            &self.model,
            &write_request,
            resolved,
        )?;
        let story_paths: BTreeSet<_> = self
            .model
            .relationships
            .iter()
            .chain(&write_request.relationship_entries)
            .map(|(_, relationship)| relationship)
            .filter(|relationship| {
                relationship.target_mode != Some(TargetMode::External)
                    && matches!(
                        relationship.relationship_type.as_str(),
                        relationship_types::HEADER
                            | relationship_types::FOOTER
                            | relationship_types::FOOTNOTES
                            | relationship_types::ENDNOTES
                            | relationship_types::COMMENTS
                    )
            })
            .filter_map(|relationship| resolve_relative_path(&body_part, &relationship.target).ok())
            .collect();
        let check_part = |part: &str| {
            part == body_part
                || story_paths.contains(part)
                || auxiliary_revisions.contains_key(part)
                || part
                    .rsplit_once('.')
                    .is_some_and(|(_, ext)| ext.eq_ignore_ascii_case("xml"))
        };
        let (bytes, report) = write_docx_s13_parts_with_report(
            write_request,
            &self.original_parts,
            Some(&self.source),
        )
        .map_err(|error| Error::SessionSave(SessionSaveError::Write(error.to_string())))?;
        let saved = ooxml_opc::unzip_parts_where(
            &bytes,
            ooxml_opc::MAX_TOTAL_UNCOMPRESSED_BYTES,
            check_part,
        )
        .map_err(|error| Error::SessionSave(SessionSaveError::Write(error)))?;
        let original = self
            .original_parts
            .iter()
            .find(|(part, _)| part == &body_part);
        let saved_body = saved.iter().find(|(part, _)| part == &body_part);
        let preserved = original
            .zip(saved_body)
            .and_then(|((_, before), (_, after))| {
                keeps_body_source(
                    before,
                    after,
                    request.paragraph_ids.as_ref()?,
                    &identities,
                    &body_part,
                    &self.parse_limits,
                    &revisions,
                )
            });
        if preserved != Some(true) || report.kept_unchanged.contains_key(&body_part) {
            return Err(Error::SessionSave(
                Unsupported::WholePart { part: body_part }.into(),
            ));
        }
        check_auxiliary_revisions(
            &self.original_parts,
            &saved,
            &body_part,
            check_part,
            &self.parse_limits,
            &auxiliary_revisions,
        )?;
        if report
            .structure_dropped
            .iter()
            .any(|part| part.part == body_part)
            && let Some(part) = request.paragraph_ids.as_ref().and_then(|plan| {
                plan.spliced_parts
                    .iter()
                    .find(|part| part.part == body_part)
            })
        {
            let body_ordinals: BTreeSet<_> = source
                .content
                .iter()
                .filter_map(|block| match block {
                    BlockContent::Paragraph(paragraph)
                        if paragraph.section_properties.is_none() =>
                    {
                        paragraph.source_ordinal
                    }
                    _ => None,
                })
                .collect();
            if part
                .changed
                .iter()
                .any(|ordinal| !body_ordinals.contains(ordinal))
            {
                return Err(Error::SessionSave(
                    Unsupported::WholePart { part: body_part }.into(),
                ));
            }
        }
        Ok(Some(PreparedSave {
            request,
            authored_ids,
        }))
    }

    /// The editing session of the current state: the source seeded as a save seeds it, then
    /// continued from the last session edit's checkpoint, or with the logged direct edits
    /// replayed before the first.
    fn replica(&self, client_id: u64) -> Result<Replica> {
        if self.dirty == Dirty::ModelChanged || self.session_baseline.is_none() {
            return Err(Error::SessionConflict);
        }
        let doc = EditingDoc::new(client_id);
        seed_from_docx_with_generation_and_limits(
            &doc,
            &self.source,
            &self.seed[..32],
            &self.parse_limits,
        )
        .map_err(|error| Error::Edit(EditError::InvalidUpdate(error)))?;
        doc.prime_save_seed_states(SAVE_SEED_MAX_PARAGRAPHS, SAVE_SEED_MAX_INFLATED_BYTES);
        let base = match &self.session_checkpoint {
            Some((checkpoint, base)) => {
                doc.restore_checkpoint(checkpoint)?;
                base.clone()
            }
            None => {
                let mut base = Sha256::digest(doc.encode_state_as_update_v1()).to_vec();
                base.extend(doc.encode_state_vector_v1());
                let identities = doc.paragraph_identities();
                let body_part = body_part(&identities);
                for edit in &self.session_edits {
                    edit.replay(&doc, &identities, &body_part)?;
                }
                base
            }
        };
        let mut model_ids = ModelIds::default();
        let aliases = self.record_paragraph_ids(&doc, &mut model_ids)?;
        Ok(Replica {
            doc,
            undo: UndoSession::new(),
            base,
            aliases,
            model_ids,
        })
    }

    fn record_paragraph_ids(
        &self,
        doc: &EditingDoc,
        model_ids: &mut ModelIds,
    ) -> Result<BTreeMap<String, BTreeMap<String, String>>> {
        let source_ids = self.source_paragraph_ids(self.session_source_body()?);
        let identities = doc.paragraph_identities();
        let body = body_part(&identities);
        let mut aliases = BTreeMap::new();
        for identity in identities.paragraphs {
            let ParagraphRef::Session { story, para_id } = identity.paragraph else {
                continue;
            };
            let fresh = identity
                .source
                .as_ref()
                .filter(|source| part_path(&source.part_uri) == body)
                .and_then(|source| source_ids.get(&source.paragraph_ordinal))
                .map(|ids| &ids.0);
            let id = fresh.cloned().or(identity.ooxml_para_id);
            if (fresh.is_some() || identity.source.is_none())
                && let Some(id) = &id
                && id != &para_id
            {
                aliases
                    .entry(story.clone())
                    .or_insert_with(BTreeMap::new)
                    .insert(id.clone(), para_id.clone());
            }
            model_ids.0.entry(story).or_default().insert(para_id, id);
        }
        Ok(aliases)
    }

    fn session_source_body(&self) -> Result<&DocumentBody> {
        self.source_body
            .as_ref()
            .or_else(|| {
                self.session_baseline
                    .as_ref()
                    .map(|baseline| &baseline.body)
            })
            .ok_or(Error::SessionConflict)
    }

    fn source_paragraph_ids(&self, body: &DocumentBody) -> BTreeMap<u32, &(String, String)> {
        if self.opened_ids.is_empty() {
            return BTreeMap::new();
        }
        let mut paragraphs = Vec::new();
        collect_paragraphs(&body.content, &mut paragraphs);
        self.opened_ids
            .iter()
            .filter_map(|(&index, ids)| Some((paragraphs.get(index)?.source_ordinal?, ids)))
            .collect()
    }

    fn adopt_paragraph_ids(
        &self,
        body: &mut DocumentBody,
        plan: &mut Option<S13ParagraphIds>,
        body_part: &str,
    ) -> Result<BTreeMap<usize, (String, String)>> {
        if self.opened_ids.is_empty() {
            return Ok(BTreeMap::new());
        }
        let ids = self.source_paragraph_ids(self.session_source_body()?);
        let plan = plan.as_mut().ok_or(Error::SessionConflict)?;
        let spliced = plan
            .spliced_parts
            .iter()
            .find(|part| part.part == body_part);
        let written: BTreeSet<_> = spliced
            .into_iter()
            .flat_map(|part| part.changed.iter().copied())
            .collect();
        let unpublished: BTreeSet<_> = self.authored_ids.values().map(|(fresh, _)| fresh).collect();
        let fresh_ids: BTreeSet<_> = ids.values().map(|(fresh, _)| fresh).collect();
        let mut authored_ids = BTreeMap::new();
        let mut published = BTreeMap::new();
        let mut index = 0;
        let mut collision = false;
        let set_id = |paragraph: &mut Arc<Paragraph>, fresh: &String| {
            if paragraph.para_id.as_ref() != Some(fresh) {
                let paragraph = Arc::make_mut(paragraph);
                paragraph.para_id = Some(fresh.clone());
                paragraph.repeated_para_id = None;
            }
        };
        visit_paragraphs_mut(&mut body.content, &mut |paragraph| {
            if let Some(ordinal) = paragraph.source_ordinal
                && let Some((fresh, authored)) = ids.get(&ordinal).copied()
            {
                set_id(paragraph, fresh);
                if written.contains(&ordinal) || !unpublished.contains(fresh) {
                    published.insert(ordinal, fresh.clone());
                } else {
                    authored_ids.insert(index, (fresh.clone(), authored.clone()));
                }
            } else if paragraph
                .para_id
                .as_ref()
                .is_some_and(|id| fresh_ids.contains(id))
            {
                collision = true;
            }
            index += 1;
        });
        if collision {
            return Err(Error::SessionConflict);
        }
        for section in body.sections.iter_mut().flatten() {
            visit_paragraphs_mut(&mut section.content, &mut |paragraph| {
                if let Some(ordinal) = paragraph.source_ordinal
                    && let Some((fresh, _)) = ids.get(&ordinal).copied()
                {
                    set_id(paragraph, fresh);
                }
            });
        }
        if !published.is_empty() {
            if let Some(part) = plan
                .patched_parts
                .iter_mut()
                .find(|part| part.part == body_part)
            {
                part.para_ids
                    .retain(|(ordinal, _)| !published.contains_key(ordinal));
                part.para_ids.extend(published);
                part.para_ids.sort_by_key(|(ordinal, _)| *ordinal);
            } else if spliced.is_some() {
                plan.assignments
                    .retain(|id| id.part != body_part || !published.contains_key(&id.ordinal));
                plan.assignments
                    .extend(
                        published
                            .into_iter()
                            .map(|(ordinal, para_id)| S13ParagraphId {
                                part: body_part.to_owned(),
                                ordinal,
                                para_id,
                            }),
                    );
            } else {
                return Err(Error::SessionConflict);
            }
        }
        Ok(authored_ids)
    }

    fn stale(&self, request: &EditRequest) -> Option<EditRefusal> {
        (request.expect_version != self.version()).then(|| {
            self.refusal(EditFailure {
                code: EditFailureCode::StaleVersion,
                reason: None,
                step_index: None,
                conflicting_step_index: None,
                target: None,
                message: "the document changed since the expected version was read".to_owned(),
            })
        })
    }

    fn batch_refusal(&self, request: &EditRequest) -> Result<Option<EditRefusal>> {
        if let Some(refusal) = self.stale(request) {
            return Ok(Some(refusal));
        }
        // The empty editor checks the budget before checking the request version.
        let probe = EditingDoc::new(1);
        match probe.validate_edits(request)? {
            Err(refusal)
                if refusal.failure.code == EditFailureCode::LimitExceeded
                    && refusal.failure.step_index.is_none() =>
            {
                Ok(Some(self.refusal(refusal.failure)))
            }
            _ => Ok(None),
        }
    }

    fn refusal(&self, failure: EditFailure) -> EditRefusal {
        EditRefusal {
            version: self.version(),
            failure,
        }
    }
}

/// `projected` with the body blocks the save keeps as source bytes taken from `source`, as the
/// projection defers or drops content they hold, such as page breaks.
fn keep_source_blocks(
    mut projected: DocumentBody,
    plan: Option<&S13ParagraphIds>,
    body_part: &str,
    source: &DocumentBody,
) -> DocumentBody {
    let Some(plan) = plan else {
        return projected;
    };
    let written: BTreeSet<u32> = plan
        .spliced_parts
        .iter()
        .filter(|part| part.part == body_part)
        .flat_map(|part| part.changed.iter().copied())
        .collect();
    let paragraphs: BTreeMap<u32, &BlockContent> = source
        .content
        .iter()
        .filter_map(|block| match block {
            BlockContent::Paragraph(paragraph) => Some((paragraph.source_ordinal?, block)),
            _ => None,
        })
        .collect();
    let standalone = |blocks: &[BlockContent]| {
        blocks
            .iter()
            .filter(|block| !matches!(block, BlockContent::Paragraph(_)))
            .count()
    };
    let others: Vec<&BlockContent> = source
        .content
        .iter()
        .filter(|block| !matches!(block, BlockContent::Paragraph(_)))
        .collect();
    let swap = |blocks: &mut [BlockContent], next: &mut usize, aligned: bool| {
        for block in blocks {
            let kept = match block {
                BlockContent::Paragraph(paragraph) => paragraph
                    .source_ordinal
                    .filter(|ordinal| !written.contains(ordinal))
                    .and_then(|ordinal| paragraphs.get(&ordinal).copied()),
                _ => {
                    *next += 1;
                    others.get(*next - 1).copied().filter(|_| {
                        if !aligned {
                            return false;
                        }
                        let mut nested = Vec::new();
                        collect_paragraphs(std::slice::from_ref(block), &mut nested);
                        !nested.iter().any(|paragraph| {
                            paragraph
                                .source_ordinal
                                .is_some_and(|ordinal| written.contains(&ordinal))
                        })
                    })
                }
            };
            if let Some(kept) = kept {
                *block = kept.clone();
            }
        }
    };
    let aligned = standalone(&projected.content) == others.len();
    swap(&mut projected.content, &mut 0, aligned);
    let in_sections: usize = projected
        .sections
        .iter()
        .flatten()
        .map(|section| standalone(&section.content))
        .sum();
    let mut next = 0;
    for section in projected.sections.iter_mut().flatten() {
        swap(&mut section.content, &mut next, in_sections == others.len());
    }
    projected
}

type RevisionKey = (String, String);
type RevisionCounts = BTreeMap<RevisionKey, usize>;

#[derive(Default)]
struct RevisionWrites {
    assigned: RevisionCounts,
    removed: RevisionCounts,
}

impl RevisionWrites {
    fn is_empty(&self) -> bool {
        self.assigned.is_empty() && self.removed.is_empty()
    }

    fn new(
        source: &DocumentBody,
        current: &DocumentBody,
        request: &DocumentBody,
        resolved: &[String],
    ) -> Option<Self> {
        Self::from_counts(
            &model_revision_counts(&source.content),
            &model_revision_counts(&current.content),
            model_revision_counts(&request.content),
            resolved,
        )
    }

    fn from_counts(
        source: &RevisionCounts,
        current: &RevisionCounts,
        mut assigned: RevisionCounts,
        resolved: &[String],
    ) -> Option<Self> {
        let mut removed = BTreeMap::new();
        let resolved: BTreeSet<_> = resolved
            .iter()
            .filter_map(|id| id.parse::<f64>().ok())
            .map(js_number)
            .collect();
        for (key, &original) in source {
            let before = current.get(key).copied().unwrap_or_default();
            let after = assigned.remove(key).unwrap_or_default();
            if after > before || (after < before && (original > 1 || !resolved.contains(&key.1))) {
                return None;
            }
            if original > after {
                removed.insert(key.clone(), original - after);
            }
        }
        let source_ids: BTreeSet<_> = source.keys().map(|(_, id)| id.as_str()).collect();
        if assigned
            .keys()
            .any(|(_, id)| source_ids.contains(id.as_str()))
        {
            return None;
        }
        Some(Self { assigned, removed })
    }
}

fn auxiliary_revision_writes(
    body_part: &str,
    source: &SavedFields,
    current: &DocumentModel,
    request: &S13SaveRequest,
    resolved: &[String],
) -> Result<BTreeMap<String, RevisionWrites>> {
    let source = auxiliary_revision_counts(
        body_part,
        &source.relationships,
        &source.headers,
        &source.footers,
        [&source.footnote_separators, &source.footnotes],
        [&source.endnote_separators, &source.endnotes],
    );
    let current = auxiliary_revision_counts(
        body_part,
        &current.relationships,
        &current.headers,
        &current.footers,
        [&current.footnote_separators, &current.footnotes],
        [&current.endnote_separators, &current.endnotes],
    );
    let mut requested = auxiliary_revision_counts(
        body_part,
        &request.relationship_entries,
        &request.header_entries,
        &request.footer_entries,
        [&request.footnote_separators, &request.footnotes],
        [&request.endnote_separators, &request.endnotes],
    );
    let paths: BTreeSet<_> = source
        .keys()
        .chain(current.keys())
        .chain(requested.keys())
        .cloned()
        .collect();
    let empty = RevisionCounts::new();
    let mut writes = BTreeMap::new();
    for path in paths {
        let revisions = RevisionWrites::from_counts(
            source.get(&path).unwrap_or(&empty),
            current.get(&path).unwrap_or(&empty),
            requested.remove(&path).unwrap_or_default(),
            resolved,
        )
        .ok_or_else(|| Error::SessionSave(Unsupported::WholePart { part: path.clone() }.into()))?;
        if !revisions.is_empty() {
            writes.insert(path, revisions);
        }
    }
    Ok(writes)
}

fn auxiliary_revision_counts(
    body_part: &str,
    relationships: &[(String, Relationship)],
    headers: &[(String, HeaderFooter)],
    footers: &[(String, HeaderFooter)],
    footnotes: [&[Note]; 2],
    endnotes: [&[Note]; 2],
) -> BTreeMap<String, RevisionCounts> {
    let mut counts = BTreeMap::new();
    for (kind, parts) in [
        (relationship_types::HEADER, headers),
        (relationship_types::FOOTER, footers),
    ] {
        for (id, story) in parts {
            if let Some((_, relationship)) = relationships.iter().find(|(key, relationship)| {
                key == id
                    && relationship.relationship_type == kind
                    && relationship.target_mode != Some(TargetMode::External)
            }) && let Ok(path) = resolve_relative_path(body_part, &relationship.target)
            {
                counts
                    .entry(path)
                    .or_insert_with(|| model_revision_counts(&story.content));
            }
        }
    }
    for (path, notes) in [
        ("word/footnotes.xml", footnotes),
        ("word/endnotes.xml", endnotes),
    ] {
        let mut combined = RevisionCounts::new();
        for note in notes.into_iter().flatten() {
            for (key, count) in model_revision_counts(&note.content) {
                *combined.entry(key).or_default() += count;
            }
        }
        if !combined.is_empty() {
            counts.insert(path.to_owned(), combined);
        }
    }
    counts.retain(|_, revisions| !revisions.is_empty());
    counts
}

fn model_revision_counts(blocks: &[BlockContent]) -> RevisionCounts {
    fn tracked<'a>(
        change: &'a TrackedInline,
        pending: &mut Vec<&'a InlineNode>,
        count: &mut impl FnMut(&'static str, f64),
    ) {
        let kind = match change.node_type.as_str() {
            "insertion" => "ins",
            "deletion" => "del",
            "moveFrom" => "moveFrom",
            "moveTo" => "moveTo",
            _ => return,
        };
        count(kind, change.info.id);
        pending.extend(&change.content);
    }

    fn field<'a>(
        structured: Option<&'a StructuredFieldContent>,
        plain: &'a [Run],
        pending: &mut Vec<&'a InlineNode>,
        runs: &mut Vec<&'a Run>,
    ) {
        if let Some(inline) = structured.and_then(|field| field.inline.as_ref()) {
            pending.extend(inline);
        } else {
            runs.extend(plain);
        }
    }

    let mut counts = BTreeMap::new();
    let mut count = |kind: &'static str, id: f64| {
        *counts
            .entry((kind.to_owned(), js_number(id.max(0.0))))
            .or_default() += 1;
    };
    let mut paragraphs = Vec::new();
    collect_paragraphs(blocks, &mut paragraphs);
    let mut pending = Vec::new();
    let mut runs = Vec::new();
    for paragraph in paragraphs {
        if let Some(change) = &paragraph.p_pr_ins {
            count("ins", change.id);
        }
        if let Some(change) = &paragraph.p_pr_del {
            count("del", change.id);
        }
        for change in paragraph.property_changes.iter().flatten() {
            count("pPrChange", change.info.id);
        }
        for item in &paragraph.content {
            match item {
                ParagraphContent::Inline(node) => pending.push(node),
                ParagraphContent::Tracked(change) => tracked(change, &mut pending, &mut count),
                _ => {}
            }
        }
        while let Some(node) = pending.pop() {
            match node {
                InlineNode::Tracked(change) => tracked(change, &mut pending, &mut count),
                InlineNode::Run(run) => runs.push(run),
                InlineNode::Hyperlink(link) => {
                    pending.extend(link.structured_children.as_ref().unwrap_or(&link.children));
                }
                InlineNode::InlineSdt(sdt) => pending.extend(&sdt.content),
                InlineNode::SimpleField(simple) => field(
                    simple.structured_result.as_ref(),
                    &simple.content,
                    &mut pending,
                    &mut runs,
                ),
                InlineNode::ComplexField(complex) => {
                    field(
                        complex.structured_code.as_ref(),
                        &complex.field_code,
                        &mut pending,
                        &mut runs,
                    );
                    field(
                        complex.structured_result.as_ref(),
                        &complex.field_result,
                        &mut pending,
                        &mut runs,
                    );
                }
                _ => {}
            }
        }
        for run in runs.drain(..) {
            for change in run.property_changes.iter().flatten() {
                count("rPrChange", change.info.id);
            }
        }
    }
    counts
}

fn keeps_body_source(
    original: &[u8],
    saved: &[u8],
    plan: &S13ParagraphIds,
    identities: &ParagraphIdentities,
    body_part: &str,
    limits: &ParseLimits,
    revisions: &RevisionWrites,
) -> Option<bool> {
    let original = std::str::from_utf8(original).ok()?;
    let saved = std::str::from_utf8(saved).ok()?;
    if (original != saved || !revisions.is_empty()) && source_has_move_markup(original, limits)? {
        return Some(false);
    }
    let original_paragraphs = paragraph_occurrences(original)?;
    let saved_paragraphs = paragraph_occurrences(saved)?;
    let splice = plan
        .spliced_parts
        .iter()
        .find(|part| part.part == body_part);
    let removed: BTreeSet<_> = splice
        .into_iter()
        .flat_map(|part| &part.removed)
        .copied()
        .collect();
    let edited_original: BTreeSet<_> = splice
        .into_iter()
        .flat_map(|part| &part.changed)
        .copied()
        .chain(removed.iter().copied())
        .collect();
    let mut anchors = splice
        .into_iter()
        .flat_map(|part| &part.inserted)
        .peekable();
    let mut saved_order = saved_paragraphs.iter();
    let mut edited_saved = BTreeSet::new();
    let mut revision_paragraphs = Vec::new();
    let mut edited_end = 0;
    let mut ids = BTreeMap::new();
    for paragraph in &original_paragraphs {
        let ordinal = paragraph.ordinal;
        while anchors
            .next_if(|anchor| **anchor == S13SpliceAnchor::Before(ordinal))
            .is_some()
        {
            let saved = saved_order.next()?.ordinal;
            edited_saved.insert(saved);
            revision_paragraphs.push((None, Some(saved)));
        }
        let edited = edited_original.contains(&ordinal) || paragraph.tag.start < edited_end;
        if edited && paragraph.tag.start >= edited_end {
            edited_end =
                paragraph.tag.start + element_span(&original[paragraph.tag.start..], &[])?.end;
        }
        if !removed.contains(&ordinal) {
            let saved = saved_order.next()?;
            if edited {
                edited_saved.insert(saved.ordinal);
                revision_paragraphs.push((Some(ordinal), Some(saved.ordinal)));
            } else if paragraph.para_id != saved.para_id {
                ids.insert(ordinal, saved.para_id.clone()?);
            }
        } else {
            revision_paragraphs.push((Some(ordinal), None));
        }
        while anchors
            .next_if(|anchor| **anchor == S13SpliceAnchor::After(ordinal))
            .is_some()
        {
            let saved = saved_order.next()?.ordinal;
            edited_saved.insert(saved);
            revision_paragraphs.push((None, Some(saved)));
        }
    }
    if saved_order.next().is_some() || anchors.next().is_some() {
        return Some(false);
    }
    let pairs = revision_paragraphs.into_iter().map(|(before, after)| {
        Some((
            paragraph_revision_markup(original, &original_paragraphs, before, limits)?,
            paragraph_revision_markup(saved, &saved_paragraphs, after, limits)?,
        ))
    });
    if !keeps_revision_markup(pairs, revisions)? {
        return Some(false);
    }
    let patched;
    let (original, original_paragraphs) = if ids.is_empty() {
        (original, original_paragraphs)
    } else {
        let mut allowed: BTreeMap<_, _> = identities
            .paragraphs
            .iter()
            .filter_map(|identity| {
                let source = identity.source.as_ref()?;
                (part_path(&source.part_uri) == body_part)
                    .then_some((source.paragraph_ordinal, identity.ooxml_para_id.as_ref()?))
            })
            .collect();
        allowed.extend(
            plan.assignments
                .iter()
                .filter(|id| id.part == body_part)
                .map(|id| (id.ordinal, &id.para_id)),
        );
        allowed.extend(
            plan.patched_parts
                .iter()
                .filter(|part| part.part == body_part)
                .flat_map(|part| part.para_ids.iter().map(|(ordinal, id)| (*ordinal, id))),
        );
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
    let same_bytes = |before: &[&str], after: &[&str]| {
        before
            .iter()
            .copied()
            .flat_map(str::bytes)
            .eq(after.iter().copied().flat_map(str::bytes))
    };
    if same_bytes(&original_slices, &saved_slices) {
        return Some(true);
    }
    let saved_id = edited_saved
        .iter()
        .find_map(|&ordinal| saved_paragraphs[ordinal as usize].para_id.as_ref())?;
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
    Some(same_bytes(&original_slices, &saved_slices))
}

fn check_auxiliary_revisions(
    original: &[(String, Vec<u8>)],
    saved: &[(String, Vec<u8>)],
    body_part: &str,
    check_part: impl Fn(&str) -> bool,
    limits: &ParseLimits,
    writes: &BTreeMap<String, RevisionWrites>,
) -> Result<()> {
    let mut parts: BTreeMap<_, (&[u8], &[u8])> = BTreeMap::new();
    for (part, bytes) in original
        .iter()
        .filter(|(part, _)| part != body_part && check_part(part))
    {
        parts.entry(part.as_str()).or_default().0 = bytes;
    }
    for (part, bytes) in saved.iter().filter(|(part, _)| part != body_part) {
        parts.entry(part.as_str()).or_default().1 = bytes;
    }
    for part in writes.keys() {
        parts.entry(part.as_str()).or_default();
    }
    let unchanged = RevisionWrites::default();
    for (part, (before, after)) in parts {
        let revisions = writes.get(part).unwrap_or(&unchanged);
        if (before != after || !revisions.is_empty())
            && keeps_auxiliary_revision_markup(before, after, limits, revisions) != Some(true)
        {
            return Err(Error::SessionSave(
                Unsupported::WholePart {
                    part: part.to_owned(),
                }
                .into(),
            ));
        }
    }
    Ok(())
}

fn keeps_auxiliary_revision_markup(
    original: &[u8],
    saved: &[u8],
    limits: &ParseLimits,
    revisions: &RevisionWrites,
) -> Option<bool> {
    let original = std::str::from_utf8(original).ok()?;
    let saved = std::str::from_utf8(saved).ok()?;
    if (original != saved || !revisions.is_empty()) && source_has_move_markup(original, limits)? {
        return Some(false);
    }
    if !has_revision_markup(original) && !has_revision_markup(saved) {
        return Some(revisions.is_empty());
    }
    let original_paragraphs = paragraph_occurrences(original)?;
    let saved_paragraphs = paragraph_occurrences(saved)?;
    let outside = Some((
        revision_markup(original, limits)?,
        revision_markup(saved, limits)?,
    ));
    let count = original_paragraphs.len().max(saved_paragraphs.len());
    let pairs = (0..count).map(|index| {
        let before = original_paragraphs
            .get(index)
            .map(|paragraph| paragraph.ordinal);
        let after = saved_paragraphs
            .get(index)
            .map(|paragraph| paragraph.ordinal);
        Some((
            paragraph_revision_markup(original, &original_paragraphs, before, limits)?,
            paragraph_revision_markup(saved, &saved_paragraphs, after, limits)?,
        ))
    });
    keeps_revision_markup(std::iter::once(outside).chain(pairs), revisions)
}

fn keeps_revision_markup<'a>(
    pairs: impl IntoIterator<Item = Option<(Vec<RevisionMarkup<'a>>, Vec<RevisionMarkup<'a>>)>>,
    revisions: &RevisionWrites,
) -> Option<bool> {
    let mut assigned = revisions.assigned.clone();
    let mut removed = RevisionCounts::new();
    for pair in pairs {
        let (original, written) = pair?;
        let mut surviving = BTreeMap::new();
        for (markup, key) in original {
            surviving.entry(markup).or_insert((key, 0usize)).1 += 1;
        }
        for (markup, key) in written {
            let remaining = surviving
                .get_mut(markup)
                .map(|(_, count)| count)
                .or_else(|| assigned.get_mut(&key));
            let Some(remaining) = remaining else {
                return Some(false);
            };
            if *remaining == 0 {
                return Some(false);
            }
            *remaining -= 1;
        }
        for (key, count) in surviving.into_values().filter(|(_, count)| *count != 0) {
            *removed.entry(key).or_default() += count;
        }
    }
    Some(removed == revisions.removed && assigned.values().all(|&count| count == 0))
}

fn source_has_move_markup(xml: &str, limits: &ParseLimits) -> Option<bool> {
    if !xml.contains("moveFrom") && !xml.contains("moveTo") {
        return Some(false);
    }
    let parsed = parse_xml(xml.as_bytes(), "story", &mut ParseBudget::new(limits)).ok()?;
    let mut pending: Vec<_> = parsed.roots.iter().collect();
    while let Some(element) = pending.pop() {
        let name = element.local_name();
        if matches!(
            name,
            "moveFrom"
                | "moveTo"
                | "moveFromRangeStart"
                | "moveFromRangeEnd"
                | "moveToRangeStart"
                | "moveToRangeEnd"
        ) && element.matches_name("w", name)
        {
            return Some(true);
        }
        pending.extend(element.child_elements());
    }
    Some(false)
}

fn is_revision_element(name: &str) -> bool {
    matches!(
        name,
        "ins" | "del" | "moveFrom" | "moveTo" | "cellIns" | "cellDel" | "cellMerge"
    ) || name.ends_with("Change")
        || name
            .strip_suffix("RangeStart")
            .or_else(|| name.strip_suffix("RangeEnd"))
            .is_some_and(|kind| {
                matches!(kind, "moveFrom" | "moveTo") || kind.starts_with("customXml")
            })
}

type RevisionMarkup<'a> = (&'a str, RevisionKey);

fn element_name(markup: &str) -> &str {
    markup
        .split(|c: char| c.is_ascii_whitespace() || c == '/' || c == '>')
        .next()
        .unwrap_or_default()
}

fn paragraph_revision_markup<'a>(
    xml: &'a str,
    paragraphs: &[ParagraphOccurrence],
    ordinal: Option<u32>,
    limits: &ParseLimits,
) -> Option<Vec<RevisionMarkup<'a>>> {
    let Some(ordinal) = ordinal else {
        return Some(Vec::new());
    };
    let start = paragraphs.get(ordinal as usize)?.tag.start;
    let tail = &xml[start..];
    let paragraph = tail.get(element_span(tail, &[])?)?;
    revision_markup(paragraph, limits)
}

fn has_revision_markup(xml: &str) -> bool {
    xml.split('<')
        .skip(1)
        .any(|markup| is_revision_element(local_name(element_name(markup))))
}

fn revision_markup<'a>(xml: &'a str, limits: &ParseLimits) -> Option<Vec<RevisionMarkup<'a>>> {
    fn collect<'a>(
        element: &XmlElement,
        markup: &'a str,
        nested: bool,
        revisions: &mut Vec<RevisionMarkup<'a>>,
    ) -> Option<()> {
        if nested && element.name == "w:p" {
            return Some(());
        }
        let mut children = markup.strip_prefix('<')?;
        if element_name(children) != element.name {
            return None;
        }
        let kind = element.local_name();
        if is_revision_element(kind) && element.matches_name("w", kind) {
            revisions.push((markup, (kind.to_owned(), revision_id(element))));
        }
        for child in element.child_elements() {
            let span = element_span(children, &[])?;
            let end = span.end;
            collect(child, children.get(span)?, true, revisions)?;
            children = &children[end..];
        }
        Some(())
    }

    if !has_revision_markup(xml) {
        return Some(Vec::new());
    }
    let parsed = parse_xml(xml.as_bytes(), "story", &mut ParseBudget::new(limits)).ok()?;
    let [root] = parsed.roots.as_slice() else {
        return None;
    };
    let xml = xml.get(element_span(xml, &[])?)?;
    let mut revisions = Vec::new();
    collect(root, xml, false, &mut revisions)?;
    Some(revisions)
}

fn revision_id(element: &XmlElement) -> String {
    let id = element
        .parse_numeric_attribute(Some("w"), "id", 1.0)
        .filter(|&id| id > 0.0)
        .unwrap_or_default();
    js_number(id)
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

/// How the session finds a body paragraph.
enum SessionTarget<'a> {
    /// The `w:p` occurrence in the source body part.
    Ordinal(u32),
    /// The Word paragraph ID it saves with.
    ParaId(String),
    Key(&'a str),
}

impl SessionTarget<'_> {
    /// The one body-part paragraph this target names.
    fn find(&self, identities: &ParagraphIdentities) -> Option<ParagraphIdentity> {
        let body_part = body_part(identities);
        let mut found = identities.paragraphs.iter().filter(|identity| {
            let in_body = identity
                .source_story
                .as_ref()
                .is_some_and(|story| part_path(&story.part_uri) == body_part);
            in_body
                && match (self, &identity.paragraph) {
                    (Self::Ordinal(ordinal), ParagraphRef::Session { .. }) => {
                        identity.source.as_ref().is_some_and(|source| {
                            source.paragraph_ordinal == *ordinal
                                && part_path(&source.part_uri) == body_part
                        })
                    }
                    (Self::ParaId(para_id), ParagraphRef::Session { .. }) => {
                        identity.ooxml_para_id.as_ref() == Some(para_id)
                    }
                    (Self::Key(key), ParagraphRef::Session { para_id, .. }) => para_id == *key,
                    (_, ParagraphRef::Source(_)) => false,
                }
        });
        let identity = found.next()?;
        found.next().is_none().then(|| identity.clone())
    }
}

#[cfg(test)]
mod tests {
    use std::borrow::Cow;
    use std::cell::Cell;

    use docx_edit::{
        ChangeTarget, EditApplication, EditCtx, EditFailureCode, EditOperation, EditRequest,
        ParagraphRef, StoryRange, project_story,
    };
    use docx_parse::block::BlockContent;
    use docx_parse::document::get_paragraph_text;
    use serde_json::{Value, json};

    use super::{Document, Outcome, SessionOp, SessionSaveError, SessionSaveOptions, Unsupported};
    use crate::Error;
    use crate::document::collect_paragraphs;

    thread_local! {
        static RUNS: Cell<usize> = const { Cell::new(0) };
    }

    pub(super) fn count_run() {
        RUNS.with(|runs| runs.set(runs.get() + 1));
    }

    fn package() -> Vec<u8> {
        let paragraph = |id: &str, text: &str| {
            format!(r#"<w:p w14:paraId="{id}"><w:r><w:t>{text}</w:t></w:r></w:p>"#)
        };
        let body = [
            paragraph("1A000001", "Alpha"),
            paragraph("1A000002", "Bravo"),
            r#"<w:p w14:paraId="1A000004" w:rsidR="00A1B2C3"><w:r w:rsidRPr="00D4E5F6"><w:t>Gam</w:t></w:r><w:r><w:t>ma</w:t></w:r></w:p>"#.to_owned(),
            r#"<w:p w14:paraId="1A000003"><w:r><w:t xml:space="preserve">Zeta </w:t></w:r><w:ins w:id="11" w:author="Source" w:date="2025-01-01T00:00:00Z"><w:r><w:t>added</w:t></w:r></w:ins></w:p>"#.to_owned(),
        ]
        .concat();
        let parts = [
            (
                "[Content_Types].xml",
                r#"<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/><Override PartName="/word/document.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"/></Types>"#.to_owned(),
            ),
            (
                "_rels/.rels",
                r#"<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="word/document.xml"/></Relationships>"#.to_owned(),
            ),
            (
                "word/document.xml",
                format!(
                    r#"<w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main" xmlns:w14="http://schemas.microsoft.com/office/word/2010/wordml"><w:body>{body}<w:sectPr/></w:body></w:document>"#
                ),
            ),
        ];
        ooxml_opc::rezip_parts(
            &parts
                .into_iter()
                .map(|(path, xml)| (path.to_owned(), xml.into_bytes()))
                .collect::<Vec<_>>(),
        )
        .unwrap()
    }

    fn batch(steps: Value) -> SessionOp<'static> {
        let request = json!({ "expectVersion": "", "steps": steps });
        SessionOp::Batch(Cow::Owned(
            EditRequest::from_json(&request.to_string())
                .unwrap()
                .unwrap(),
        ))
    }

    fn paragraph(para_id: &str) -> Value {
        json!({ "kind": "paragraph", "story": "body", "paraId": para_id })
    }

    fn suggest() -> Value {
        json!({ "author": "Reviewer", "date": "2026-01-01T00:00:00Z" })
    }

    fn application(outcome: &Outcome) -> &EditApplication {
        match outcome {
            Outcome::Applied(application) => application,
            other => panic!("{other:?}"),
        }
    }

    /// What an outcome reports apart from its replica's version tokens.
    fn reported(outcome: &Outcome) -> String {
        match outcome {
            Outcome::Applied(application) => {
                format!(
                    "{:?} {:?}",
                    application.changed_stories, application.receipts
                )
            }
            other => format!("{other:?}"),
        }
    }

    #[test]
    fn mf07_writer_cap_refuses_a_session_edit_before_adoption() {
        let mut parts = ooxml_opc::unzip_parts(&package()).unwrap();
        parts.push((
            "word/Numbering.xml".to_owned(),
            concat!(
                r#"<w:numbering xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">"#,
                r#"<w:abstractNum w:abstractNumId="0"/>"#,
                "</w:numbering>",
            )
            .as_bytes()
            .to_vec(),
        ));
        parts.extend((parts.len()..5000).map(|index| (format!("opaque/{index}.bin"), Vec::new())));
        let source = ooxml_opc::rezip_parts(&parts).unwrap();
        let mut document = Document::open(&source).unwrap();
        let version = document.version();
        let SessionOp::Batch(mut request) = batch(json!([{
            "op": "insertText", "target": paragraph("1A000001"), "at": "end", "text": " appended",
        }])) else {
            unreachable!();
        };
        request.to_mut().expect_version = version.clone();
        for result in [
            document.validate_edits(&request).map(|_| ()),
            document.apply_edits(&request).map(|_| ()),
        ] {
            assert!(
                matches!(&result, Err(Error::SessionSave(SessionSaveError::Write(message)))
                    if message.contains("zip entry count exceeds")),
                "{result:?}"
            );
        }
        assert_eq!(document.version(), version);
        assert_eq!(document.save().unwrap(), source);
    }

    #[test]
    fn m1_refuse_lossy_equation_deletion() {
        let body_part = "word/document.xml";
        let mut parts = ooxml_opc::unzip_parts(&package()).unwrap();
        let (_, document) = parts
            .iter_mut()
            .find(|(part, _)| part == body_part)
            .unwrap();
        *document = concat!(
            r#"<w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main" "#,
            r#"xmlns:w14="http://schemas.microsoft.com/office/word/2010/wordml" "#,
            r#"xmlns:m="http://schemas.openxmlformats.org/officeDocument/2006/math"><w:body>"#,
            r#"<w:p w14:paraId="10000001"><m:oMath><m:r><m:t>x=1</m:t></m:r></m:oMath></w:p>"#,
            r#"<w:p w14:paraId="10000002"><w:r><w:t>&#x41;</w:t></w:r></w:p>"#,
            "</w:body></w:document>",
        )
        .as_bytes()
        .to_vec();
        let source = ooxml_opc::rezip_parts(&parts).unwrap();
        let document = Document::open(&source).unwrap();
        let replica = document.replica(7).unwrap();
        let first = &replica.doc.paragraphs("body").unwrap()[0].para_id;
        let end = replica.doc.paragraph_mark_position(first).unwrap().index + 1;
        let context = EditCtx::local("Reviewer", "2026-01-01T00:00:00Z");
        let deletion = replica
            .doc
            .delete_range(
                &context.clone().suggesting(),
                StoryRange::new("body", 0, end),
            )
            .unwrap();
        replica
            .doc
            .accept_change(
                &context,
                &ChangeTarget::Revision(deletion.revision_ids[0].clone()),
            )
            .unwrap();
        let request = replica
            .doc
            .save_docx_request(&SessionSaveOptions::default())
            .unwrap()
            .unwrap();
        assert!(
            request
                .paragraph_ids
                .unwrap()
                .spliced_parts
                .iter()
                .any(|part| {
                    part.part == body_part && part.removed == [0] && part.changed.is_empty()
                })
        );

        assert!(matches!(
            document.prepare_session_save(&replica.doc, &[]),
            Err(Error::SessionSave(SessionSaveError::Unsupported(Unsupported::WholePart { part })))
                if part == body_part
        ));
    }

    fn check_revision_write(
        original: &str,
        written: &str,
        revisions: &super::RevisionWrites,
    ) -> Option<bool> {
        let part = "word/document.xml";
        let plan = serde_json::from_value(json!({
            "splicedParts": [{ "part": part, "sha256": "", "changed": [0] }],
        }))
        .unwrap();
        let identities = super::ParagraphIdentities {
            session_id: String::new(),
            package_sha256: None,
            paragraphs: Vec::new(),
        };
        let wrap = |content: &str| {
            format!(
                r#"<w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"><w:body><w:p>{content}</w:p></w:body></w:document>"#
            )
        };
        super::keeps_body_source(
            wrap(original).as_bytes(),
            wrap(written).as_bytes(),
            &plan,
            &identities,
            part,
            &super::ParseLimits::default(),
            revisions,
        )
    }

    #[test]
    fn m1_refuses_displaced_source_move_range_end() {
        let start = r#"<w:moveFromRangeStart w:id="12" w:name="move"/>"#;
        let moved = r#"<w:moveFrom w:id="13" w:author="Ada"><w:r><w:delText>A</w:delText></w:r></w:moveFrom>"#;
        let end = r#"<w:moveFromRangeEnd w:id="12"/>"#;
        let text = "<w:r><w:t>B</w:t></w:r>";
        let original = format!("{start}{moved}{end}{text}");
        let displaced = format!("{start}{moved}{text}{end}");
        assert_eq!(
            check_revision_write(&original, &displaced, &super::RevisionWrites::default()),
            Some(false)
        );
    }

    #[test]
    fn m1_refuses_renumbering_a_surviving_revision() {
        let revision = r#"<w:ins w:id="12" w:author="Source" w:date="2025-01-01T00:00:00Z"/>"#;
        let renumbered = revision.replace(r#"w:id="12""#, r#"w:id="99""#);
        assert_eq!(
            check_revision_write(revision, &renumbered, &super::RevisionWrites::default()),
            Some(false)
        );
        let revisions = super::RevisionWrites {
            assigned: [(("ins".to_owned(), "99".to_owned()), 1)].into(),
            ..Default::default()
        };
        assert_eq!(
            check_revision_write(revision, &renumbered, &revisions),
            Some(false)
        );
    }

    #[test]
    fn m1_checks_revisions_in_written_auxiliary_parts() {
        let body = "word/document.xml";
        let header = "word/header1.xml";
        let source = concat!(
            r#"<w:hdr xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main" xmlns:zz="urn:example:unknown">"#,
            r#"<w:p><w:ins w:id="11" w:author="Source"><w:r><w:t>First</w:t></w:r></w:ins>"#,
            r#"<w:ins w:id="12" w:author="Source" zz:mark="7"><w:r><w:t>Second</w:t></w:r></w:ins></w:p></w:hdr>"#,
        );
        let original = [
            (body.to_owned(), b"original body".to_vec()),
            (header.to_owned(), source.as_bytes().to_vec()),
        ];
        let saved = [
            (body.to_owned(), b"edited body".to_vec()),
            (
                header.to_owned(),
                source.replace(r#" zz:mark="7""#, "").into_bytes(),
            ),
        ];
        let limits = super::ParseLimits::default();
        let unchanged = std::collections::BTreeMap::new();
        assert!(matches!(
            super::check_auxiliary_revisions(
                &original, &saved, body, |_| true, &limits, &unchanged,
            ),
            Err(Error::SessionSave(SessionSaveError::Unsupported(Unsupported::WholePart { part })))
                if part == header
        ));

        let resolved = super::RevisionWrites {
            removed: [(("ins".to_owned(), "11".to_owned()), 1)].into(),
            ..Default::default()
        };
        let kept = source.replace(
            r#"<w:ins w:id="11" w:author="Source"><w:r><w:t>First</w:t></w:r></w:ins>"#,
            "",
        );
        let lost = kept.replace(r#" zz:mark="7""#, "");
        let writes = [(header.to_owned(), resolved)].into();
        for (written, expected) in [(kept, true), (lost, false)] {
            let saved = [(header.to_owned(), written.into_bytes())];
            assert_eq!(
                super::check_auxiliary_revisions(
                    &original,
                    &saved,
                    body,
                    |_| true,
                    &limits,
                    &writes
                )
                .is_ok(),
                expected
            );
        }
    }

    #[test]
    fn m1_checks_exact_surviving_revision_markup() {
        let deletion =
            r#"<w:del w:id="12" w:author="Source"><w:r><w:delText>old</w:delText></w:r></w:del>"#;
        let split = concat!(
            r#"<w:ins w:id="12" w:author="Source"><w:r><w:t>A</w:t></w:r></w:ins>"#,
            r#"<w:ins w:id="12" w:author="Source"><w:r><w:t>B</w:t></w:r></w:ins>"#,
        );
        let section = r#"<w:pPr><w:sectPr><w:sectPrChange w:id="12" w:author="Source"><w:sectPr><w:type w:val="nextPage"/></w:sectPr></w:sectPrChange></w:sectPr></w:pPr>"#;
        let range = r#"<w:moveFromRangeStart w:id="12" w:name="Original"/>"#;
        let run = r#"<w:r><w:rPr><w:rPrChange w:id="12" w:author="Source"><w:rPr><w:i/></w:rPr></w:rPrChange></w:rPr><w:t>Text</w:t></w:r>"#;
        let authored = concat!(
            r#"<w:ins w:id="11" w:author="Ada" w:date="2025-01-01T00:00:00Z"><w:r><w:t>A</w:t></w:r></w:ins>"#,
            r#"<w:ins w:id="11" w:author="Bob" w:date="2025-01-02T00:00:00Z"><w:r><w:t>B</w:t></w:r></w:ins>"#,
        );
        let swapped = concat!(
            r#"<w:ins w:id="11" w:author="Bob" w:date="2025-01-02T00:00:00Z"><w:r><w:t>A</w:t></w:r></w:ins>"#,
            r#"<w:ins w:id="11" w:author="Ada" w:date="2025-01-01T00:00:00Z"><w:r><w:t>B</w:t></w:r></w:ins>"#,
        );
        let revisions = super::RevisionWrites::default();
        for (case, source, written) in [
            ("dropped deletion", deletion, String::new()),
            (
                "merged split insertions",
                split,
                split.replace(r#"</w:ins><w:ins w:id="12" w:author="Source">"#, ""),
            ),
            (
                "changed section revision",
                section,
                section.replace("nextPage", "continuous"),
            ),
            (
                "changed move range",
                range,
                range.replace("Original", "Changed"),
            ),
            (
                "lost previous run formatting",
                run,
                run.replace("<w:i/>", ""),
            ),
            ("swapped revision metadata", authored, swapped.to_owned()),
        ] {
            assert_eq!(
                check_revision_write(source, source, &revisions),
                Some(true),
                "{case}"
            );
            assert_eq!(
                check_revision_write(source, &written, &revisions),
                Some(false),
                "{case}"
            );
        }
        let resolved = super::RevisionWrites {
            removed: [(("del".to_owned(), "12".to_owned()), 1)].into(),
            ..Default::default()
        };
        assert_eq!(check_revision_write(deletion, "", &resolved), Some(true));
    }

    #[test]
    fn m1_checks_surviving_revision_attributes_and_counts() {
        for kind in ["ins", "del", "moveFrom", "moveTo", "rPrChange", "pPrChange"] {
            let revision = format!(
                r#"<w:{kind} w:id="12" w:author="Source" w:date="2025-01-01T00:00:00Z"/>"#,
            );
            for modified in [
                revision.repeat(2),
                revision.replace(r#"w:id="12""#, r#"w:id="+12""#),
                revision.replace(r#" w:author="Source""#, ""),
                revision.replace(r#" w:date="2025-01-01T00:00:00Z""#, ""),
            ] {
                assert_eq!(
                    check_revision_write(&revision, &modified, &super::RevisionWrites::default(),),
                    Some(false),
                    "{modified}"
                );
            }
        }
    }

    #[test]
    fn m1_validate_unchanged_save_clock() {
        let document = Document::open(&package()).unwrap();
        let replica = document.replica(1).unwrap();
        let options = SessionSaveOptions {
            now: "invalid clock".to_owned(),
            ..SessionSaveOptions::default()
        };
        assert!(matches!(
            replica.doc.save_docx_request(&options),
            Err(SessionSaveError::Write(_))
        ));
    }

    #[test]
    fn r2_retained_save_request_does_not_write_the_package() {
        let mut parts = ooxml_opc::unzip_parts(&package()).unwrap();
        let (_, document) = parts
            .iter_mut()
            .find(|(path, _)| path == "word/document.xml")
            .unwrap();
        *document = std::str::from_utf8(document)
            .unwrap()
            .replace(
                r#"<w:p w14:paraId="1A000001">"#,
                concat!(
                    r#"<w:p w14:paraId="1A000001"><w:pPr><w:sectPr>"#,
                    r#"<w:type w:val="nextPage"/></w:sectPr></w:pPr>"#,
                ),
            )
            .into_bytes();
        let source = ooxml_opc::rezip_parts(&parts).unwrap();
        let document = Document::open(&source).unwrap();
        let replica = document.replica(1).unwrap();
        replica
            .run(&SessionOp::Replace {
                story: "body".to_owned(),
                key: "1A000001".to_owned(),
                text: "Updated".to_owned(),
                context: EditCtx::local("Reviewer", "2026-01-01T00:00:00Z"),
            })
            .unwrap();
        let options = SessionSaveOptions {
            now: "invalid clock".to_owned(),
            ..SessionSaveOptions::default()
        };
        let request = replica.doc.save_docx_request(&options).unwrap().unwrap();
        assert!(request.determinism.validate().is_err());
    }

    #[test]
    fn r2_batch_budget_is_checked_before_replica_creation() {
        let mut document = Document::open(&package()).unwrap();
        document.model_mut();
        let version = document.version();
        let SessionOp::Batch(mut request) = batch(json!([{
            "op": "insertText", "target": paragraph("1A000001"), "at": "end", "text": "a",
        }])) else {
            unreachable!();
        };
        let request = request.to_mut();
        request.expect_version = version.clone();
        assert!(matches!(
            document.validate_edits(request),
            Err(Error::SessionConflict)
        ));
        let EditOperation::InsertText { text, .. } = &mut request.steps[0].operation else {
            unreachable!();
        };
        *text = "a".repeat((1 << 20) + 1);
        let validation = document.validate_edits(request).unwrap().unwrap_err();
        assert_eq!(validation.version, version);
        assert_eq!(validation.failure.code, EditFailureCode::LimitExceeded);
        assert_eq!(
            document.apply_edits(request).unwrap().unwrap_err(),
            validation
        );
        assert_eq!(document.version(), version);
    }

    /// Step `step` of a cycle of edits, built from what the session reported for earlier steps.
    fn step(step: usize, outcomes: &[Outcome]) -> SessionOp<'static> {
        let back = |back: usize| application(&outcomes[outcomes.len() - back]);
        let inserted = |at: usize| back(at).receipts[0].new_paragraphs[0].para_id.clone();
        let revision = |at: usize| back(at).receipts[0].revision_ids[0].clone();
        match step % 14 {
            0 => batch(json!([{
                "op": "insertParagraphs",
                "target": { "story": "body", "paraId": "1A000002" },
                "at": "end",
                "paragraphs": [{ "text": format!("Inserted {step}") }],
            }])),
            1 => batch(json!([{
                "op": "insertText", "target": paragraph("1A000001"), "at": "end",
                "text": format!(" {step}"),
            }])),
            2 => batch(json!([{
                "op": "replaceText", "target": paragraph(&inserted(2)),
                "text": format!("Suggested {step}"), "suggest": suggest(),
            }])),
            3 => SessionOp::Reject(ChangeTarget::Revision(revision(1))),
            4 => SessionOp::Replace {
                story: "body".to_owned(),
                key: inserted(4),
                text: format!("Replaced {step}"),
                context: EditCtx::local("Reviewer", "2026-01-01T00:00:00Z").suggesting(),
            },
            5 => batch(json!([{
                "op": "insertText", "target": paragraph("1A000001"), "at": "end",
                "text": format!(" suggested {step}"), "suggest": suggest(),
            }])),
            6 => SessionOp::Reject(ChangeTarget::Revision(revision(1))),
            7 => batch(json!([{
                "op": "replaceText", "target": paragraph("1A000002"),
                "text": format!("Bravo {step}"), "suggest": suggest(),
            }])),
            8 => SessionOp::Accept(ChangeTarget::Revision(revision(1))),
            9 => batch(json!([{
                "op": "insertParagraphs",
                "target": { "story": "body", "paraId": "1A000002" },
                "at": "end",
                "paragraphs": [{ "text": format!("Deleted {step}") }],
            }])),
            10 => batch(json!([{
                "op": "deleteParagraphs", "story": "body",
                "firstParaId": inserted(1), "lastParaId": inserted(1),
            }])),
            11 => batch(json!([{
                "op": "replaceText", "target": paragraph("1A000001"), "text": "Alpha",
            }])),
            12 => batch(json!([{
                "op": "insertText", "target": paragraph("1A000004"), "at": "end",
                "text": format!(" {step}"),
            }])),
            _ => batch(json!([{
                "op": "replaceText", "target": paragraph("1A000004"), "text": "Gamma",
            }])),
        }
    }

    #[test]
    fn a_checkpointed_session_continues_as_one_live_session() {
        let mut document = Document::open(&package()).unwrap();
        document
            .replace_paragraph_text("1A000002", "Bravo direct")
            .unwrap();
        let live = document.replica(1).unwrap();
        let options = SessionSaveOptions::default();
        let mut outcomes = vec![];
        for index in 0..224 {
            let op = step(index, &outcomes);
            let before = live.doc.version();
            let expected = live.run(&op).unwrap();
            if live.doc.version() != before {
                let _ = live.doc.save_docx_request(&options).unwrap();
            }
            RUNS.with(|runs| runs.set(0));
            let actual = document.commit(1, false, |_, _| Ok(op)).unwrap();
            assert_eq!(RUNS.with(Cell::get), 1, "step {index}");
            assert_eq!(reported(&actual), reported(&expected), "step {index}");
            outcomes.push(actual);
        }
        assert!(document.session_edits.is_empty());

        let restored = document.replica(1).unwrap();
        assert_eq!(
            restored.doc.encode_state_vector_v1(),
            live.doc.encode_state_vector_v1()
        );
        let identities = live.doc.paragraph_identities();
        assert_eq!(restored.doc.paragraph_identities(), identities);
        for identity in identities.paragraphs {
            if let ParagraphRef::Session { story, .. } = identity.paragraph {
                assert_eq!(
                    project_story(&restored.doc, &story).unwrap(),
                    project_story(&live.doc, &story).unwrap(),
                    "{story}"
                );
            }
        }
        let saved = live.doc.save_docx_request(&options).unwrap().unwrap();
        assert_eq!(
            restored.doc.save_docx_request(&options).unwrap().unwrap(),
            saved
        );
        let texts = |blocks: &[BlockContent]| {
            let mut paragraphs = Vec::new();
            collect_paragraphs(blocks, &mut paragraphs);
            paragraphs
                .into_iter()
                .map(|paragraph| (paragraph.source_ordinal, get_paragraph_text(paragraph)))
                .collect::<Vec<_>>()
        };
        assert_eq!(
            texts(&document.model.body.content),
            texts(&saved.document.content)
        );
        assert_eq!(document.session_plan, saved.paragraph_ids);
    }
}
