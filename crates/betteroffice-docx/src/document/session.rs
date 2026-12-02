use std::collections::{BTreeMap, BTreeSet};

use docx_edit::save::session::SessionSaveOptions;
use docx_edit::{
    ChangeTarget, DocumentVersion, EditApplication, EditCtx, EditError, EditFailure,
    EditFailureCode, EditRefusal, EditRequest, EditValidation, EditingDoc, ParagraphIdentities,
    ParagraphIdentity, ParagraphRef, Receipt, UndoSession,
    seed_from_docx_with_generation_and_limits,
};
use docx_parse::block::BlockContent;
use docx_parse::document::DocumentBody;
use docx_parse::serializer::{
    S13ParagraphIds, S13SaveOptions, S13SaveRequest, SerializerDeterminism,
    write_docx_s13_parts_with_report,
};
use ooxml_edit::DryRunOptions;

use super::{
    Dirty, Document, Locator, SAVE_SEED_MAX_INFLATED_BYTES, SAVE_SEED_MAX_PARAGRAPHS, body_part,
    part_path, plain_run_template, save_report, story_paragraph_range,
};
use crate::{DryRun, Error, Result, SaveOptions};

/// The Yrs client the source is seeded as, which every replica of it shares.
const SEED_CLIENT_ID: u64 = 1;
/// The largest client id a JavaScript peer encodes exactly.
const MAX_CLIENT_ID: u64 = (1 << 53) - 1;

pub(super) fn validate_client_id(client_id: u64) -> Result<()> {
    if client_id == SEED_CLIENT_ID || client_id > MAX_CLIENT_ID {
        return Err(Error::InvalidClientId {
            client_id,
            max: MAX_CLIENT_ID,
        });
    }
    Ok(())
}

/// A version-token nonce for one open of the source `seed` names.
pub(super) fn version_nonce(seed: &str) -> u64 {
    ooxml_edit::mint_nonce(0, u64::from_str_radix(&seed[..16], 16).unwrap_or_default())
}

/// An edit run on the editing session.
#[cfg_attr(test, derive(Clone))]
pub(super) enum SessionOp {
    Batch(EditRequest),
    Accept(ChangeTarget),
    Reject(ChangeTarget),
    Replace {
        story: String,
        key: String,
        text: String,
        context: EditCtx,
    },
    Remote(Vec<u8>),
}

/// The editing session of a document's current state.
pub(super) struct Replica {
    pub(super) doc: EditingDoc,
    undo: UndoSession,
    /// The state vector of the seeded source, which checkpoints are taken against.
    base: Vec<u8>,
}

impl Replica {
    pub(super) fn run(&self, op: &SessionOp) -> Result<Outcome> {
        #[cfg(test)]
        tests::count_run();
        Ok(match op {
            SessionOp::Batch(request) => {
                let mut request = request.clone();
                request.expect_version = self.doc.version();
                match self.doc.apply_edits(&request, &self.undo)? {
                    Ok(application) if application.applied => Outcome::Applied(application),
                    Ok(application) => Outcome::Unchanged(application),
                    Err(refusal) => Outcome::Refused(refusal),
                }
            }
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
            SessionOp::Remote(update) => {
                let before = self.doc.encode_state_as_update_v1();
                self.doc.apply_update_v1(update)?;
                if self.doc.holds_pending_update() {
                    return Err(Error::MissingUpdateDependencies);
                }
                Outcome::Synced(self.doc.encode_state_as_update_v1() != before)
            }
        })
    }
}

#[cfg_attr(test, derive(Debug))]
pub(super) enum Outcome {
    Applied(EditApplication),
    Unchanged(EditApplication),
    Refused(EditRefusal),
    Resolved(Receipt),
    /// Whether a remote update changed the state.
    Synced(bool),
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
        if let Some(refusal) = self.stale(request) {
            return Ok(Err(refusal));
        }
        docx_parse::nesting::with_nesting_stack(self.nesting_depth, || {
            let replica = self.replica()?;
            let mut session_request = request.clone();
            session_request.expect_version = replica.doc.version();
            let mut validation = match replica.doc.validate_edits(&session_request)? {
                Ok(validation) => validation,
                Err(refusal) => return Ok(Err(self.refusal(refusal.failure))),
            };
            validation.base_version = self.version();
            if validation.would_apply {
                if let Outcome::Refused(refusal) =
                    replica.run(&SessionOp::Batch(request.clone()))?
                {
                    return Ok(Err(self.refusal(refusal.failure)));
                }
                replica
                    .doc
                    .save_docx_request(&SessionSaveOptions::default())
                    .map_err(Error::SessionSave)?;
            }
            Ok(Ok(validation))
        })
    }

    /// What [`Document::apply_edits`] would produce, per step and story and, with
    /// `options.save_report`, as the report a save would return, without changing the document,
    /// its version, its history or its collaborators. Calculation is not produced.
    pub fn dry_run(
        &self,
        request: &EditRequest,
        options: &DryRunOptions,
    ) -> Result<std::result::Result<DryRun, EditRefusal>> {
        if let Some(refusal) = self.stale(request) {
            return Ok(Err(refusal));
        }
        docx_parse::nesting::with_nesting_stack(self.nesting_depth, || {
            let replica = self.replica()?;
            let mut session_request = request.clone();
            session_request.expect_version = replica.doc.version();
            let mut dry = match replica.doc.dry_run(&session_request, options)? {
                Ok(dry) => dry,
                Err(refusal) => return Ok(Err(self.refusal(refusal.failure))),
            };
            dry.base_version = self.version();
            if !dry.would_apply {
                return Ok(Ok(self.with_report(dry, options, None)?));
            }
            if let Outcome::Refused(refusal) = replica.run(&SessionOp::Batch(request.clone()))? {
                return Ok(Err(self.refusal(refusal.failure)));
            }
            let saved = replica
                .doc
                .save_docx_request(&SessionSaveOptions::default())
                .map_err(Error::SessionSave)?;
            Ok(Ok(self.with_report(dry, options, saved)?))
        })
    }

    fn with_report(
        &self,
        dry: docx_edit::DryRun,
        options: &DryRunOptions,
        saved: Option<S13SaveRequest>,
    ) -> Result<DryRun> {
        let save_report = if !options.save_report {
            None
        } else if let Some(saved) = saved {
            let determinism = SerializerDeterminism {
                seed: self.seed.clone(),
                now: SaveOptions::default().now,
            };
            let request = S13SaveRequest {
                determinism,
                options: S13SaveOptions::default(),
                numbering: saved
                    .numbering
                    .or_else(|| Some(self.model.numbering.clone())),
                ..saved
            };
            let (bytes, report) = write_docx_s13_parts_with_report(
                request,
                &self.original_parts,
                Some(&self.source),
            )?;
            Some(save_report(bytes, report, false))
        } else {
            Some(self.save_report()?)
        };
        Ok(DryRun {
            base_version: dry.base_version,
            would_apply: dry.would_apply,
            steps: dry.steps,
            affected: dry.affected,
            calculation: None,
            save_report,
        })
    }

    /// Applies every step of `request` or none, through the editing session. A step in
    /// suggesting mode records an attributed tracked change. A batch the save cannot write is
    /// refused with [`Error::SessionSave`] and changes nothing.
    pub fn apply_edits(
        &mut self,
        request: &EditRequest,
    ) -> Result<std::result::Result<EditApplication, EditRefusal>> {
        if let Some(refusal) = self.stale(request) {
            return Ok(Err(refusal));
        }
        let base_version = self.version();
        match self.commit(|_| Ok(SessionOp::Batch(request.clone())))? {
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
            Outcome::Resolved(_) | Outcome::Synced(_) => {
                unreachable!("a batch is applied, unchanged or refused")
            }
        }
    }

    /// The Yrs client this document edits as: its collaboration client id, or the seed's.
    pub fn client_id(&self) -> u64 {
        self.client_id.unwrap_or(SEED_CLIENT_ID)
    }

    pub fn is_collaborative(&self) -> bool {
        self.client_id.is_some()
    }

    /// The Yrs state vector of the editing session.
    pub fn encode_state_vector_v1(&self) -> Result<Vec<u8>> {
        self.read_session(|doc| Ok(doc.encode_state_vector_v1()))
    }

    /// The editing session's whole state, the seeded source included, as one Yrs update.
    pub fn encode_state_as_update_v1(&self) -> Result<Vec<u8>> {
        self.read_session(|doc| Ok(doc.encode_state_as_update_v1()))
    }

    /// The Yrs update a peer at `remote_state_vector` lacks.
    pub fn encode_diff_v1(&self, remote_state_vector: &[u8]) -> Result<Vec<u8>> {
        self.read_session(|doc| Ok(doc.encode_diff_v1(remote_state_vector)?))
    }

    /// Applies a peer's Yrs update and returns whether it changed the document. The update is
    /// adopted only when it integrates completely and the session save can write the result;
    /// otherwise the error is returned and the document is unchanged.
    pub fn apply_update_v1(&mut self, update: &[u8]) -> Result<bool> {
        if self.client_id.is_none() {
            return Err(Error::NotCollaborative);
        }
        match self.commit(|_| Ok(SessionOp::Remote(update.to_vec())))? {
            Outcome::Synced(changed) => Ok(changed),
            _ => unreachable!("a remote update is synced"),
        }
    }

    fn read_session<T>(&self, read: impl FnOnce(&EditingDoc) -> Result<T>) -> Result<T> {
        docx_parse::nesting::with_nesting_stack(self.nesting_depth, || read(&self.replica()?.doc))
    }

    /// Accepts the tracked changes `target` names, source revisions and session suggestions alike.
    pub fn accept_change(&mut self, target: &ChangeTarget) -> Result<Receipt> {
        self.resolve(|_| Ok(SessionOp::Accept(target.clone())))
    }

    /// Rejects the tracked changes `target` names; see [`Document::accept_change`].
    pub fn reject_change(&mut self, target: &ChangeTarget) -> Result<Receipt> {
        self.resolve(|_| Ok(SessionOp::Reject(target.clone())))
    }

    fn resolve(&mut self, op: impl FnOnce(&EditingDoc) -> Result<SessionOp>) -> Result<Receipt> {
        match self.commit(op)? {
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
            (Err(Error::ParagraphNotFound(_)), Locator::Id(key)) => SessionTarget::Key {
                key: key.to_owned(),
                plain: self
                    .paragraphs()
                    .into_iter()
                    .filter(|paragraph| plain_run_template(paragraph).is_some())
                    .filter_map(|paragraph| paragraph.para_id.clone())
                    .collect(),
            },
            (Err(error), _) => return Err(error),
        };
        self.resolve(|session| {
            let identity = target
                .find(&session.paragraph_identities())
                .ok_or_else(|| Error::ParagraphNotFound(label.to_owned()))?;
            if let SessionTarget::Key { plain, .. } = &target
                && !identity
                    .ooxml_para_id
                    .as_ref()
                    .is_some_and(|para_id| plain.contains(para_id))
            {
                return Err(unsupported());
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
    pub(super) fn commit(
        &mut self,
        op: impl FnOnce(&EditingDoc) -> Result<SessionOp>,
    ) -> Result<Outcome> {
        docx_parse::nesting::with_nesting_stack(self.nesting_depth, || {
            let replica = self.replica()?;
            let op = op(&replica.doc)?;
            let before = replica.doc.version();
            let outcome = replica.run(&op)?;
            if matches!(
                outcome,
                Outcome::Refused(_) | Outcome::Unchanged(_) | Outcome::Synced(false)
            ) || (!matches!(outcome, Outcome::Synced(_)) && replica.doc.version() == before)
            {
                return Ok(outcome);
            }
            let checkpoint = replica.doc.checkpoint(&replica.base)?;
            let Some(request) = replica
                .doc
                .save_docx_request(&SessionSaveOptions::default())
                .map_err(Error::SessionSave)?
            else {
                return Ok(outcome);
            };
            let baseline = self
                .session_baseline
                .as_ref()
                .ok_or(Error::SessionConflict)?;
            let body_part = body_part(&replica.doc.paragraph_identities());
            let model = &mut self.model;
            model.body = keep_source_blocks(
                request.document,
                request.paragraph_ids.as_ref(),
                &body_part,
                &baseline.body,
            );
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
            self.session_checkpoint = Some(checkpoint);
            self.authored_ids.clear();
            self.dirty = Dirty::Session;
            self.generation += 1;
            Ok(outcome)
        })
    }

    /// The editing session of the current state: the source seeded as a save seeds it, then
    /// continued from the last session edit's checkpoint, or with the logged direct edits
    /// replayed before the first.
    pub(super) fn replica(&self) -> Result<Replica> {
        if self.dirty == Dirty::ModelChanged || self.session_baseline.is_none() {
            return Err(Error::SessionConflict);
        }
        let seeded = EditingDoc::new(SEED_CLIENT_ID);
        seed_from_docx_with_generation_and_limits(
            &seeded,
            &self.source,
            &self.seed[..32],
            &self.parse_limits,
        )
        .map_err(|error| Error::Edit(EditError::InvalidUpdate(error)))?;
        seeded.prime_save_seed_states(SAVE_SEED_MAX_PARAGRAPHS, SAVE_SEED_MAX_INFLATED_BYTES);
        let doc = match self.client_id {
            None => seeded,
            Some(client_id) => {
                let peer = EditingDoc::new(client_id);
                peer.join_seeded(&seeded, self.source.clone().into(), client_id)
                    .map_err(|error| Error::Edit(EditError::InvalidUpdate(error.to_string())))?;
                peer.prime_save_seed_states(SAVE_SEED_MAX_PARAGRAPHS, SAVE_SEED_MAX_INFLATED_BYTES);
                peer
            }
        };
        let base = doc.encode_state_vector_v1();
        match &self.session_checkpoint {
            Some(checkpoint) => doc.restore_checkpoint(checkpoint)?,
            None => {
                let identities = doc.paragraph_identities();
                let body_part = body_part(&identities);
                for edit in &self.session_edits {
                    edit.replay(&doc, &identities, &body_part)?;
                }
            }
        }
        Ok(Replica {
            doc,
            undo: UndoSession::new(),
            base,
        })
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

    pub(super) fn refusal(&self, failure: EditFailure) -> EditRefusal {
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
                    others.get(*next - 1).copied().filter(|_| aligned)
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

/// How the session finds a body paragraph.
enum SessionTarget {
    /// The `w:p` occurrence in the source body part.
    Ordinal(u32),
    /// The Word paragraph ID it saves with.
    ParaId(String),
    /// Its session key, and the Word paragraph IDs of the plain body paragraphs.
    Key {
        key: String,
        plain: BTreeSet<String>,
    },
}

impl SessionTarget {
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
                    (Self::Key { key, .. }, ParagraphRef::Session { para_id, .. }) => {
                        para_id == key
                    }
                    (_, ParagraphRef::Source(_)) => false,
                }
        });
        let identity = found.next()?;
        found.next().is_none().then(|| identity.clone())
    }
}

#[cfg(test)]
mod tests {
    use std::cell::Cell;

    use docx_edit::{
        ChangeTarget, EditApplication, EditCtx, EditRequest, ParagraphRef, project_story,
    };
    use docx_parse::block::BlockContent;
    use docx_parse::document::get_paragraph_text;
    use serde_json::{Value, json};

    use super::{Document, Outcome, SessionOp};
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

    /// Workers opening the same bytes in the same order share their open counts, so the nonces
    /// must differ beyond them.
    #[test]
    fn versions_of_one_source_differ_beyond_the_open_count() {
        let bytes = package();
        let one = Document::open(&bytes).unwrap();
        let mut two = Document::open(&bytes).unwrap();
        assert_ne!((one.version_nonce ^ two.version_nonce) as u32, 0);
        let mut request = match batch(json!([
            { "op": "replaceText", "target": paragraph("1A000001"), "text": "Changed" },
        ])) {
            SessionOp::Batch(request) => request,
            _ => unreachable!(),
        };
        request.expect_version = one.version();
        let refusal = two.apply_edits(&request).unwrap().unwrap_err();
        assert_eq!(
            refusal.failure.code,
            docx_edit::EditFailureCode::StaleVersion
        );
    }

    fn batch(steps: Value) -> SessionOp {
        let request = json!({ "expectVersion": "", "steps": steps });
        SessionOp::Batch(
            EditRequest::from_json(&request.to_string())
                .unwrap()
                .unwrap(),
        )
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

    /// Step `step` of a cycle of edits, built from what the session reported for earlier steps.
    fn step(step: usize, outcomes: &[Outcome]) -> SessionOp {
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
        let live = document.replica().unwrap();
        let mut outcomes = vec![];
        for index in 0..224 {
            let op = step(index, &outcomes);
            let expected = live.run(&op).unwrap();
            RUNS.with(|runs| runs.set(0));
            let actual = document.commit(|_| Ok(op)).unwrap();
            assert_eq!(RUNS.with(Cell::get), 1, "step {index}");
            assert_eq!(reported(&actual), reported(&expected), "step {index}");
            outcomes.push(actual);
        }

        let restored = document.replica().unwrap();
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
        let options = Default::default();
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
