use std::collections::HashSet;

use betteroffice_pptx::{Presentation, Proposal as EngineProposal, ProposalRequest};
use serde::{Deserialize, Deserializer, Serialize};

use super::PptxAgentPresentation;
use crate::Result;
use crate::proposals::{MAX_PROPOSALS, closed, limit, validate};

pub use crate::proposals::{ProposalStatus, ProposalSummary, RejectResult};
pub use betteroffice_pptx::{ProposalChangeKind, ProposalEdit};

pub type Proposal = crate::proposals::Proposal<ProposalChange>;
pub type AcceptResult = crate::proposals::AcceptResult<Receipt>;

/// What accepting a proposal changed.
#[derive(Clone, Debug, PartialEq, Eq, Serialize, Deserialize)]
#[serde(rename_all = "camelCase")]
pub struct Receipt {
    /// False when the deck was already as proposed.
    pub applied: bool,
    /// Of the deck since.
    pub version: String,
    pub changed_slides: usize,
}

#[derive(Clone, Debug, PartialEq, Serialize, Deserialize)]
#[serde(rename_all = "camelCase", deny_unknown_fields)]
pub struct ProposeRequest {
    pub author: String,
    #[serde(default, skip_serializing_if = "Option::is_none")]
    pub note: Option<String>,
    pub edits: Vec<ProposalEdit>,
}

#[derive(Clone, Debug, PartialEq, Eq, Serialize, Deserialize)]
#[serde(rename_all = "camelCase")]
pub struct ProposalChange {
    #[serde(rename = "ref")]
    pub reference: String,
    /// Counted from 1 in the proposed deck; a deleted slide's in the current one.
    pub slide: usize,
    pub story: String,
    pub start: usize,
    pub old_text: String,
    pub new_text: String,
    #[serde(default, skip_serializing_if = "Option::is_none")]
    pub kind: Option<ProposalChangeKind>,
    pub slide_id: String,
    #[serde(
        default,
        skip_serializing_if = "Option::is_none",
        deserialize_with = "present_index"
    )]
    pub before_index: Option<Option<usize>>,
    #[serde(
        default,
        skip_serializing_if = "Option::is_none",
        deserialize_with = "present_index"
    )]
    pub after_index: Option<Option<usize>>,
}

fn present_index<'de, D: Deserializer<'de>>(
    deserializer: D,
) -> std::result::Result<Option<Option<usize>>, D::Error> {
    Option::deserialize(deserializer).map(Some)
}

fn changes(deck: &Presentation, proposal: EngineProposal) -> Result<Vec<ProposalChange>> {
    let slides = deck.proposal_slide_strip(&proposal.id)?;
    Ok(proposal
        .changes
        .into_iter()
        .map(|change| {
            let index = slides
                .iter()
                .find(|slide| slide.slide_id == change.slide_id)
                .and_then(|slide| slide.preview_index.or(slide.live_index));
            ProposalChange {
                reference: change.shape_id.unwrap_or_else(|| change.slide_id.clone()),
                slide: index.unwrap_or_default() + 1,
                story: String::new(),
                start: 0,
                old_text: change.old_text,
                new_text: change.new_text,
                kind: change.kind,
                slide_id: change.slide_id,
                before_index: change.before_index,
                after_index: change.after_index,
            }
        })
        .collect())
}

impl PptxAgentPresentation {
    pub fn propose(&mut self, request: ProposeRequest) -> Result<Proposal> {
        let ProposeRequest {
            author,
            note,
            edits,
        } = request;
        validate(&author, note.as_deref(), edits.len())?;
        let deck = &self.presentation;
        let version = deck.version().to_string();
        let live = deck.proposals()?;
        if live.len() >= MAX_PROPOSALS {
            return Err(limit());
        }
        let slot = self.proposals.slot(|id| live.iter().any(|p| &p.id == id))?;
        let proposal = deck.propose(ProposalRequest {
            agent_id: author.clone(),
            note: note.clone(),
            edits,
        })?;
        let id = proposal.id.clone();
        let changes = changes(deck, proposal).inspect_err(|_| {
            deck.reject_proposal(&id);
        })?;
        self.proposals.forget(|older| *older == id);
        Ok(self
            .proposals
            .insert(slot, author, note, version, changes, id))
    }

    pub fn list_proposals(&self) -> Result<Vec<ProposalSummary>> {
        let live = self.presentation.proposals()?;
        Ok(self
            .proposals
            .held
            .iter()
            .filter_map(|held| {
                let mut summary = held.value.summary();
                if summary.status == ProposalStatus::Pending {
                    let engine = live.iter().find(|p| p.id == held.data)?;
                    summary.stale_refs.clone_from(&engine.stale_targets);
                    summary.stale = !summary.stale_refs.is_empty();
                }
                Some(summary)
            })
            .collect())
    }

    pub fn review(&self, id: &str) -> Result<Proposal> {
        let held = self.proposals.get(id)?;
        let mut value = held.value.clone();
        if value.status == ProposalStatus::Pending {
            value.stale_refs = self.live(&held.data)?.stale_targets;
            value.stale = !value.stale_refs.is_empty();
            if !value.stale {
                let preview = self.presentation.preview_proposal(&held.data)?;
                value.changes = changes(&self.presentation, preview.proposal)?;
            }
        }
        Ok(value)
    }

    fn live(&self, id: &str) -> Result<EngineProposal> {
        self.presentation
            .proposals()?
            .into_iter()
            .find(|p| p.id == id)
            .ok_or_else(closed)
    }

    pub fn accept(&mut self, id: &str) -> Result<AcceptResult> {
        self.accept_by(id, |deck, engine| {
            Ok(deck.accept_proposal(engine, false)?.applied)
        })
    }

    pub(super) fn accept_by(
        &mut self,
        id: &str,
        apply: impl FnOnce(&Presentation, &str) -> Result<bool>,
    ) -> Result<AcceptResult> {
        let value = self.review(id)?.fresh()?;
        let outcome = |change: &ProposalChange| {
            let mut change = change.clone();
            (change.slide, change.before_index, change.after_index) = (0, None, None);
            if change.kind == Some(ProposalChangeKind::Inserted) {
                // Another new shape or slide may take the id first.
                (change.reference, change.slide_id) = Default::default();
            }
            change
        };
        let deck = &self.presentation;
        let slides = value.changes.iter().map(|change| &change.slide_id);
        let changed_slides = slides.collect::<HashSet<_>>().len();
        self.proposals.accept(value, outcome, |engine| {
            Ok(Receipt {
                applied: apply(deck, engine)?,
                version: deck.version().to_string(),
                changed_slides,
            })
        })
    }

    pub fn reject(&mut self, id: &str) -> Result<RejectResult> {
        self.proposals
            .reject(id, |engine| self.presentation.reject_proposal(engine))
    }

    pub fn discard(&mut self, id: &str) -> Result<()> {
        self.proposals.discard(id, |engine| {
            self.presentation.reject_proposal(engine);
        })
    }

    pub fn export(&self, proposal: Option<&str>) -> Result<Vec<u8>> {
        let deck = &self.presentation;
        let Some(id) = proposal else {
            return Ok(deck.save()?);
        };
        self.review(id)?.fresh()?;
        Ok(deck.save_proposal(&self.proposals.get(id)?.data)?)
    }
}
