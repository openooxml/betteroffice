use docx_edit::save::session::SessionSaveOptions;
use docx_edit::{
    DocumentVersion, EditApplication, EditRefusal, EditRequest, Proposal, ProposalAcceptance,
    ProposalError, ProposalPreview, ProposalRequest,
};
use docx_parse::serializer::S13SaveRequest;

use super::Document;
use super::session::{Outcome, Replica, SessionOp};
use crate::{Error, Result};

impl Document {
    /// Records `request` as a pending proposal without changing the document. A batch
    /// [`Document::apply_edits`] would refuse, or the session save could not write, is refused.
    /// Proposals are local to this replica and never synced.
    pub fn propose(&mut self, request: ProposalRequest) -> Result<Proposal> {
        docx_parse::nesting::with_nesting_stack(self.nesting_depth, || {
            let replica = self.replica()?;
            let version = self.version();
            self.proposals
                .propose(&replica.doc, &replica.doc, request, |edit| {
                    stage(&replica, edit, &version).map(|(application, _)| application)
                })
        })
    }

    /// The pending proposals in proposal order, each with its stale targets.
    pub fn proposals(&self) -> Result<Vec<Proposal>> {
        if self.proposals.is_empty() {
            return Ok(Vec::new());
        }
        docx_parse::nesting::with_nesting_stack(self.nesting_depth, || {
            Ok(self.proposals.proposals(&self.replica()?.doc))
        })
    }

    /// Proposal `id` as it would apply to the current state, which stays unchanged.
    pub fn preview_proposal(&self, id: &str) -> Result<ProposalPreview> {
        self.staged_proposal(id).map(|(preview, _)| preview)
    }

    /// Renders page `target` of the document as proposal `id` would leave it.
    #[cfg(feature = "raster")]
    pub fn render_proposal(
        &self,
        id: &str,
        target: crate::PngTarget,
        options: &crate::RenderOptions,
    ) -> Result<crate::RenderedPage> {
        let (_, saved) = self.staged_proposal(id)?;
        docx_parse::nesting::with_nesting_stack(self.nesting_depth, || match saved {
            Some(request) => {
                let bytes = self.session_request_bytes(request)?;
                self.render_png_bytes(&bytes, target, options)
            }
            None => self.render_png(target, options),
        })
    }

    /// Applies proposal `id` as [`Document::apply_edits`] would and removes it. A proposal whose
    /// targets changed since it was made is refused as stale unless `force`.
    pub fn accept_proposal(&mut self, id: &str, force: bool) -> Result<ProposalAcceptance> {
        self.accept(id, force, None)
    }

    /// [`Document::accept_proposal`] with every edit recorded as a tracked change by the
    /// proposal's author at `date`.
    pub fn accept_proposal_tracked(
        &mut self,
        id: &str,
        force: bool,
        date: &str,
    ) -> Result<ProposalAcceptance> {
        self.accept(id, force, Some(date))
    }

    /// Removes proposal `id`; false when none is pending.
    pub fn reject_proposal(&mut self, id: &str) -> bool {
        self.proposals.reject(id)
    }

    fn accept(&mut self, id: &str, force: bool, date: Option<&str>) -> Result<ProposalAcceptance> {
        self.proposals.get(id)?;
        let store = self.proposals.clone();
        let base_version = self.version();
        let outcome = self.commit(|doc| {
            Ok(SessionOp::Batch(
                store.accept_request(id, doc, force, date)?,
            ))
        })?;
        let mut application = match outcome {
            Outcome::Applied(application) | Outcome::Unchanged(application) => application,
            Outcome::Refused(refusal) => {
                return Err(ProposalError::Refused(self.refusal(refusal.failure)).into());
            }
            Outcome::Resolved(_) | Outcome::Synced(_) => {
                unreachable!("a batch is applied, unchanged or refused")
            }
        };
        application.base_version = base_version;
        application.version = self.version();
        self.proposals.reject(id);
        Ok(ProposalAcceptance {
            proposal_id: id.to_owned(),
            tracked: date.is_some(),
            application,
        })
    }

    /// The preview of proposal `id` and the session save request of the state it leaves.
    fn staged_proposal(&self, id: &str) -> Result<(ProposalPreview, Option<S13SaveRequest>)> {
        self.proposals.get(id)?;
        docx_parse::nesting::with_nesting_stack(self.nesting_depth, || {
            let replica = self.replica()?;
            let version = self.version();
            let mut saved = None;
            let preview = self
                .proposals
                .preview(id, &replica.doc, &replica.doc, |edit| {
                    let (application, request) = stage(&replica, edit, &version)?;
                    saved = request;
                    Ok::<_, Error>(application)
                })?;
            Ok((preview, saved))
        })
    }
}

/// Runs `edit` on `replica`, refused when the policy or the session save refuses it.
fn stage(
    replica: &Replica,
    edit: &EditRequest,
    version: &DocumentVersion,
) -> Result<(EditApplication, Option<S13SaveRequest>)> {
    match replica.run(&SessionOp::Batch(edit.clone()))? {
        Outcome::Applied(application) => {
            let saved = replica
                .doc
                .save_docx_request(&SessionSaveOptions::default())
                .map_err(Error::SessionSave)?;
            Ok((application, saved))
        }
        Outcome::Unchanged(application) => Ok((application, None)),
        Outcome::Refused(refusal) => Err(ProposalError::Refused(EditRefusal {
            version: version.clone(),
            failure: refusal.failure,
        })
        .into()),
        Outcome::Resolved(_) | Outcome::Synced(_) => {
            unreachable!("a batch is applied, unchanged or refused")
        }
    }
}
