use std::collections::BTreeSet;
use std::sync::atomic::{AtomicU64, Ordering};

use docx_edit::save::session::SessionSaveOptions;
use docx_edit::{
    ChangeTarget, DocumentVersion, EditApplication, EditCtx, EditError, EditFailure,
    EditFailureCode, EditRefusal, EditRequest, EditValidation, EditingDoc, ParagraphIdentities,
    ParagraphIdentity, ParagraphRef, Receipt, UndoSession,
    seed_from_docx_with_generation_and_limits,
};

use super::{
    Dirty, Document, Locator, SAVE_SEED_MAX_INFLATED_BYTES, SAVE_SEED_MAX_PARAGRAPHS, body_part,
    part_path, plain_run_template, story_paragraph_range,
};
use crate::{Error, Result};

static OPENED: AtomicU64 = AtomicU64::new(0);

/// A version-token nonce no other document opened by this process shares.
pub(super) fn version_nonce(seed: &str) -> u64 {
    let digest = u64::from_str_radix(&seed[..16], 16).unwrap_or_default();
    digest ^ OPENED.fetch_add(1, Ordering::Relaxed).rotate_left(32)
}

/// An edit the editing session holds, replayed in order over a fresh seed.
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
}

/// The editing session of a document's current state.
struct Replica {
    doc: EditingDoc,
    undo: UndoSession,
}

impl Replica {
    fn run(&self, op: &SessionOp) -> Result<Outcome> {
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
        })
    }
}

enum Outcome {
    Applied(EditApplication),
    Unchanged(EditApplication),
    Refused(EditRefusal),
    Resolved(Receipt),
}

fn resolve_context() -> EditCtx {
    EditCtx::local(String::new(), String::new())
}

fn replay_failed(index: usize) -> Error {
    Error::Edit(EditError::InvalidUpdate(format!(
        "session edit {index} did not replay as it applied"
    )))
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
            Outcome::Resolved(_) => unreachable!("a batch is applied, unchanged or refused"),
        }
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
    /// when the session save can write it.
    fn commit(&mut self, op: impl FnOnce(&EditingDoc) -> Result<SessionOp>) -> Result<Outcome> {
        docx_parse::nesting::with_nesting_stack(self.nesting_depth, || {
            let replica = self.replica()?;
            let op = op(&replica.doc)?;
            let outcome = replica.run(&op)?;
            if matches!(outcome, Outcome::Refused(_) | Outcome::Unchanged(_)) {
                return Ok(outcome);
            }
            let request = replica
                .doc
                .save_docx_request(&SessionSaveOptions::default())
                .map_err(Error::SessionSave)?
                .ok_or_else(|| replay_failed(self.session_ops.len()))?;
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
            self.session_ops.push(op);
            self.authored_ids.clear();
            self.dirty = Dirty::Session;
            self.generation += 1;
            Ok(outcome)
        })
    }

    /// The editing session of the current state: the source seeded as a save seeds it, with
    /// every logged edit replayed.
    fn replica(&self) -> Result<Replica> {
        if self.dirty == Dirty::ModelChanged || self.session_baseline.is_none() {
            return Err(Error::SessionConflict);
        }
        let doc = EditingDoc::new(1);
        seed_from_docx_with_generation_and_limits(
            &doc,
            &self.source,
            &self.seed[..32],
            &self.parse_limits,
        )
        .map_err(|error| Error::Edit(EditError::InvalidUpdate(error)))?;
        doc.prime_save_seed_states(SAVE_SEED_MAX_PARAGRAPHS, SAVE_SEED_MAX_INFLATED_BYTES);
        let identities = doc.paragraph_identities();
        let body_part = body_part(&identities);
        for edit in &self.session_edits {
            edit.replay(&doc, &identities, &body_part)?;
        }
        let replica = Replica {
            doc,
            undo: UndoSession::new(),
        };
        for (index, op) in self.session_ops.iter().enumerate() {
            if !matches!(replica.run(op)?, Outcome::Applied(_) | Outcome::Resolved(_)) {
                return Err(replay_failed(index));
            }
        }
        Ok(replica)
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

    fn refusal(&self, failure: EditFailure) -> EditRefusal {
        EditRefusal {
            version: self.version(),
            failure,
        }
    }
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
