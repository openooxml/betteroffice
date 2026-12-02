//! Edit batches proposed for review: staged, listed, previewed, then accepted or rejected as one
//! unit. A proposal whose target paragraphs changed since it was made is stale.

use std::collections::{BTreeMap, BTreeSet};
use std::fmt;

use ooxml_edit::ProposalIds;
pub use ooxml_edit::{MAX_PENDING_PROPOSALS, MAX_PROPOSAL_EDITS};
use serde::{Deserialize, Serialize};
use serde_json::Value;
use yrs::Transact;

use crate::canonical::paragraph_checksums;
use crate::{
    EditApplication, EditError, EditHistory, EditOperation, EditRefusal, EditRequest, EditSource,
    EditStep, EditSuggestion, EditTextView, EditingDoc, ParagraphTarget, ParagraphText,
    ReadParagraphsRequest, SearchScope, TextTarget,
};

#[derive(Clone, Debug, PartialEq, Eq, Serialize, Deserialize)]
#[serde(rename_all = "camelCase", deny_unknown_fields)]
pub struct ProposalRequest {
    /// Who proposes; an accepted tracked proposal records its changes by this name.
    pub agent_id: String,
    #[serde(default, skip_serializing_if = "Option::is_none")]
    pub note: Option<String>,
    pub edits: Vec<EditStep>,
}

#[derive(Clone, Copy, Debug, PartialEq, Eq, Serialize, Deserialize)]
#[serde(rename_all = "camelCase")]
pub enum ProposalChangeKind {
    Changed,
    Inserted,
    Deleted,
}

/// One paragraph the proposal changes, with its accepted-view text before and after.
#[derive(Clone, Debug, PartialEq, Eq, Serialize, Deserialize)]
#[serde(rename_all = "camelCase")]
pub struct ProposalChange {
    pub kind: ProposalChangeKind,
    pub story: String,
    pub para_id: String,
    pub old_text: String,
    pub new_text: String,
}

#[derive(Clone, Debug, PartialEq, Eq, Serialize, Deserialize)]
#[serde(rename_all = "camelCase")]
pub struct Proposal {
    pub id: String,
    pub agent_id: String,
    #[serde(default, skip_serializing_if = "Option::is_none")]
    pub note: Option<String>,
    pub edits: Vec<EditStep>,
    pub changes: Vec<ProposalChange>,
    /// Target paragraphs changed or removed since the proposal was made, paragraphs that entered
    /// or left a span it deletes, and changed sections by closing paragraph (`final` for the last).
    pub stale_targets: Vec<ParagraphTarget>,
}

/// A proposal as it would apply now, and the accepted-view paragraphs of the stories it changes.
#[derive(Clone, Debug, PartialEq, Eq, Serialize, Deserialize)]
#[serde(rename_all = "camelCase")]
pub struct ProposalPreview {
    pub proposal: Proposal,
    pub paragraphs: Vec<ParagraphText>,
}

#[derive(Clone, Debug, PartialEq, Eq, Serialize, Deserialize)]
#[serde(rename_all = "camelCase")]
pub struct ProposalAcceptance {
    pub proposal_id: String,
    pub tracked: bool,
    pub application: EditApplication,
}

#[derive(Debug)]
#[non_exhaustive]
pub enum ProposalError {
    NotFound(String),
    Stale(Vec<ParagraphTarget>),
    Invalid(String),
    /// The edit policy refused the proposal's batch.
    Refused(EditRefusal),
    Edit(EditError),
}

impl fmt::Display for ProposalError {
    fn fmt(&self, formatter: &mut fmt::Formatter<'_>) -> fmt::Result {
        match self {
            Self::NotFound(id) => write!(formatter, "no proposal {id}"),
            Self::Stale(targets) => {
                formatter.write_str("stale proposal targets:")?;
                for target in targets {
                    write!(formatter, " {}/{}", target.story, target.para_id)?;
                }
                Ok(())
            }
            Self::Invalid(message) => write!(formatter, "invalid proposal: {message}"),
            Self::Refused(refusal) => formatter.write_str(&refusal.failure.message),
            Self::Edit(error) => error.fmt(formatter),
        }
    }
}

impl std::error::Error for ProposalError {}

impl From<EditError> for ProposalError {
    fn from(error: EditError) -> Self {
        Self::Edit(error)
    }
}

/// Pending proposals and the baseline of each one's target paragraphs. Local to one replica.
#[derive(Clone, Debug, Default)]
pub struct ProposalStore {
    ids: ProposalIds,
    pending: Vec<Proposal>,
    baselines: BTreeMap<String, Baseline>,
}

/// What a proposal was reviewed against.
#[derive(Clone, Debug, Default)]
struct Baseline {
    /// Each target paragraph by (story, session key), with its content checksum.
    checksums: BTreeMap<(String, String), u64>,
    /// Each deleted span's story and paragraphs in order.
    spans: Vec<(String, Vec<String>)>,
    /// The authored properties of each section a step sets or splits, by closing paragraph.
    sections: BTreeMap<String, Value>,
}

/// What a proposal's batch did to a state.
struct Staged {
    changes: Vec<ProposalChange>,
    baseline: Baseline,
    paragraphs: Vec<ParagraphText>,
}

impl ProposalStore {
    pub fn is_empty(&self) -> bool {
        self.pending.is_empty()
    }

    pub fn len(&self) -> usize {
        self.pending.len()
    }

    pub fn get(&self, id: &str) -> Result<&Proposal, ProposalError> {
        self.pending
            .iter()
            .find(|proposal| proposal.id == id)
            .ok_or_else(|| ProposalError::NotFound(id.to_owned()))
    }

    /// Records `request` as pending. `stage` must apply the batch it is given to `staged`, a
    /// replica of `doc`'s state that may be `doc` itself, and refuse what cannot apply.
    pub fn propose<E: From<ProposalError>>(
        &mut self,
        doc: &EditingDoc,
        staged: &EditingDoc,
        request: ProposalRequest,
        stage: impl FnOnce(&EditRequest) -> Result<EditApplication, E>,
    ) -> Result<Proposal, E> {
        if request.agent_id.trim().is_empty()
            || request.edits.is_empty()
            || request.edits.len() > MAX_PROPOSAL_EDITS
        {
            return Err(ProposalError::Invalid(format!(
                "an agent and 1 to {MAX_PROPOSAL_EDITS} edits are required"
            ))
            .into());
        }
        if self.pending.len() >= MAX_PENDING_PROPOSALS {
            return Err(ProposalError::Invalid(format!(
                "{MAX_PENDING_PROPOSALS} proposals are already pending"
            ))
            .into());
        }
        let staged = stage_edits(doc, staged, &request.edits, stage)?;
        let proposal = Proposal {
            id: self.ids.allocate(),
            agent_id: request.agent_id,
            note: request.note,
            edits: request.edits,
            changes: staged.changes,
            stale_targets: Vec::new(),
        };
        self.baselines.insert(proposal.id.clone(), staged.baseline);
        self.pending.push(proposal.clone());
        Ok(proposal)
    }

    /// Every pending proposal in proposal order, with its stale targets in `doc`.
    pub fn proposals(&self, doc: &EditingDoc) -> Vec<Proposal> {
        self.pending
            .iter()
            .map(|proposal| {
                let mut proposal = proposal.clone();
                proposal.stale_targets = self.stale(&proposal.id, doc);
                proposal
            })
            .collect()
    }

    /// The target paragraphs of proposal `id` that changed in `doc` since it was made.
    pub fn stale_targets(
        &self,
        id: &str,
        doc: &EditingDoc,
    ) -> Result<Vec<ParagraphTarget>, ProposalError> {
        self.get(id)?;
        Ok(self.stale(id, doc))
    }

    /// Stages proposal `id` as [`ProposalStore::propose`] does, against `doc` as it is now.
    pub fn preview<E: From<ProposalError>>(
        &self,
        id: &str,
        doc: &EditingDoc,
        staged: &EditingDoc,
        stage: impl FnOnce(&EditRequest) -> Result<EditApplication, E>,
    ) -> Result<ProposalPreview, E> {
        let mut proposal = self.get(id)?.clone();
        proposal.stale_targets = self.stale(id, doc);
        let staged = stage_edits(doc, staged, &proposal.edits, stage)?;
        proposal.changes = staged.changes;
        Ok(ProposalPreview {
            proposal,
            paragraphs: staged.paragraphs,
        })
    }

    /// The batch that accepts proposal `id` in `doc`: its edits as proposed, or with
    /// `tracked_date` each records a tracked change by the proposal's agent at that date. A
    /// stale proposal is refused unless `force`, which applies the edits as written, so a deleted
    /// span covers the paragraphs between its ends now.
    pub fn accept_request(
        &self,
        id: &str,
        doc: &EditingDoc,
        force: bool,
        tracked_date: Option<&str>,
    ) -> Result<EditRequest, ProposalError> {
        let proposal = self.get(id)?;
        if tracked_date.is_some_and(|date| date.trim().is_empty()) {
            return Err(ProposalError::Invalid(
                "a tracked acceptance requires a date".to_owned(),
            ));
        }
        if !force {
            let stale = self.stale(id, doc);
            if !stale.is_empty() {
                return Err(ProposalError::Stale(stale));
            }
        }
        let suggest = tracked_date.map(|date| EditSuggestion {
            author: proposal.agent_id.clone(),
            date: date.to_owned(),
        });
        Ok(EditRequest {
            expect_version: doc.version(),
            source: EditSource::Agent,
            history: EditHistory::Separate,
            steps: proposal
                .edits
                .iter()
                .cloned()
                .map(|mut step| {
                    if suggest.is_some() {
                        step.suggest.clone_from(&suggest);
                    }
                    step
                })
                .collect(),
        })
    }

    /// Removes proposal `id`; false when none is pending.
    pub fn reject(&mut self, id: &str) -> bool {
        self.baselines.remove(id);
        let before = self.pending.len();
        self.pending.retain(|proposal| proposal.id != id);
        before != self.pending.len()
    }

    pub fn clear(&mut self) {
        self.pending.clear();
        self.baselines.clear();
    }

    fn stale(&self, id: &str, doc: &EditingDoc) -> Vec<ParagraphTarget> {
        let Some(baseline) = self.baselines.get(id) else {
            return Vec::new();
        };
        let mut current: BTreeMap<&str, (Vec<String>, BTreeMap<String, u64>)> = BTreeMap::new();
        for story in baseline
            .checksums
            .keys()
            .map(|(story, _)| story)
            .chain(baseline.spans.iter().map(|(story, _)| story))
        {
            current.entry(story).or_insert_with(|| {
                let sums = paragraph_checksums(doc, story).unwrap_or_default();
                let order = sums.iter().map(|(id, _)| id.clone()).collect();
                (order, sums.into_iter().collect())
            });
        }
        let mut stale = BTreeSet::new();
        for ((story, para_id), checksum) in &baseline.checksums {
            if current[story.as_str()].1.get(para_id) != Some(checksum) {
                stale.insert((story.clone(), para_id.clone()));
            }
        }
        for (story, reviewed) in &baseline.spans {
            let order = &current[story.as_str()].0;
            let now = span(order, &reviewed[0], &reviewed[reviewed.len() - 1]);
            if now == reviewed.as_slice() {
                continue;
            }
            let (was, is): (BTreeSet<_>, BTreeSet<_>) =
                (reviewed.iter().collect(), now.iter().collect());
            let mut moved: Vec<&String> = was.symmetric_difference(&is).copied().collect();
            if moved.is_empty() {
                moved = reviewed.iter().collect();
            }
            stale.extend(moved.into_iter().map(|id| (story.clone(), id.clone())));
        }
        if !baseline.sections.is_empty() {
            let now = doc.list_sections().unwrap_or_default();
            for (id, authored) in &baseline.sections {
                let section = now
                    .iter()
                    .find(|section| &section.closing_paragraph_id == id);
                if section.map(|section| &section.authored) != Some(authored) {
                    stale.insert(("body".to_owned(), id.clone()));
                }
            }
        }
        stale
            .into_iter()
            .map(|(story, para_id)| ParagraphTarget { story, para_id })
            .collect()
    }
}

/// The paragraphs of `order` from `first` through `last`, empty when either is missing or out
/// of order.
fn span<'a>(order: &'a [String], first: &str, last: &str) -> &'a [String] {
    let position = |id: &str| order.iter().position(|candidate| candidate == id);
    match (position(first), position(last)) {
        (Some(first), Some(last)) if first <= last => &order[first..=last],
        _ => &[],
    }
}

/// One story's paragraphs in order, each with its accepted-view text and content checksum.
#[derive(Default)]
struct StoryState {
    order: Vec<String>,
    paragraphs: BTreeMap<String, (String, u64)>,
    texts: Vec<ParagraphText>,
}

impl StoryState {
    fn read(doc: &EditingDoc, story: &str) -> Self {
        let Ok(sums) = paragraph_checksums(doc, story) else {
            return Self::default();
        };
        let texts = doc
            .read_paragraphs(&ReadParagraphsRequest {
                story: Some(story.to_owned()),
                para_ids: None,
                view: EditTextView::Accepted,
            })
            .map(|read| read.paragraphs)
            .unwrap_or_default();
        let by_id: BTreeMap<&str, &str> = texts
            .iter()
            .map(|paragraph| (paragraph.para_id.as_str(), paragraph.text.as_str()))
            .collect();
        let paragraphs = sums
            .iter()
            .map(|(para_id, sum)| {
                let text = by_id.get(para_id.as_str()).copied().unwrap_or_default();
                (para_id.clone(), (text.to_owned(), *sum))
            })
            .collect();
        Self {
            order: sums.into_iter().map(|(para_id, _)| para_id).collect(),
            paragraphs,
            texts,
        }
    }
}

fn story_ids(doc: &EditingDoc) -> Vec<String> {
    let txn = doc.yrs_doc().transact();
    let Some(stories) = yrs::ReadTxn::get_map(&txn, crate::STORIES) else {
        return Vec::new();
    };
    crate::live_stories(&stories, &txn)
        .map(|(id, _)| id.to_owned())
        .collect()
}

fn stage_edits<E: From<ProposalError>>(
    doc: &EditingDoc,
    staged: &EditingDoc,
    edits: &[EditStep],
    stage: impl FnOnce(&EditRequest) -> Result<EditApplication, E>,
) -> Result<Staged, E> {
    let sections = addressed_sections(doc, edits);
    let before: BTreeMap<String, StoryState> = story_ids(doc)
        .into_iter()
        .map(|story| {
            let state = StoryState::read(doc, &story);
            (story, state)
        })
        .collect();
    let request = EditRequest {
        expect_version: staged.version(),
        source: EditSource::Agent,
        history: EditHistory::Separate,
        steps: edits.to_vec(),
    };
    let application = stage(&request)?;
    if !application.applied {
        return Err(ProposalError::Invalid("the edits change nothing".to_owned()).into());
    }
    let empty = StoryState::default();
    let mut changes = Vec::new();
    let mut touched = BTreeSet::new();
    let mut paragraphs = Vec::new();
    for story in &application.changed_stories {
        let after = StoryState::read(staged, story);
        let before = before.get(story).unwrap_or(&empty);
        for para_id in &after.order {
            let (new_text, sum) = &after.paragraphs[para_id];
            let (kind, old_text) = match before.paragraphs.get(para_id) {
                None => (ProposalChangeKind::Inserted, String::new()),
                Some((_, old_sum)) if old_sum == sum => continue,
                Some((old_text, _)) => (ProposalChangeKind::Changed, old_text.clone()),
            };
            touched.insert((story.clone(), para_id.clone()));
            changes.push(ProposalChange {
                kind,
                story: story.clone(),
                para_id: para_id.clone(),
                old_text,
                new_text: new_text.clone(),
            });
        }
        for para_id in &before.order {
            if !after.paragraphs.contains_key(para_id) {
                touched.insert((story.clone(), para_id.clone()));
                changes.push(ProposalChange {
                    kind: ProposalChangeKind::Deleted,
                    story: story.clone(),
                    para_id: para_id.clone(),
                    old_text: before.paragraphs[para_id].0.clone(),
                    new_text: String::new(),
                });
            }
        }
        paragraphs.extend(after.texts);
    }
    touched.extend(edits.iter().flat_map(named_paragraphs));
    let resolved_ranges = application.receipts.iter().filter_map(|receipt| {
        let step = edits.get(usize::try_from(receipt.step_index).ok()?)?;
        resolves_its_target(step).then_some(receipt.range.as_ref()?)
    });
    for range in resolved_ranges {
        let (first, last) = (&range.start.para_id, &range.end.para_id);
        let resolved = before
            .get(&range.story)
            .map(|state| span(&state.order, first, last))
            .unwrap_or_default();
        let resolved: Vec<&String> = if resolved.is_empty() {
            vec![first, last]
        } else {
            resolved.iter().collect()
        };
        touched.extend(
            resolved
                .into_iter()
                .map(|para_id| (range.story.clone(), para_id.clone())),
        );
    }
    let checksums = touched
        .into_iter()
        .filter_map(|(story, para_id)| {
            let sum = before.get(&story)?.paragraphs.get(&para_id)?.1;
            Some(((story, para_id), sum))
        })
        .collect();
    let spans = edits
        .iter()
        .filter_map(|step| match &step.operation {
            EditOperation::DeleteParagraphs {
                story,
                first_para_id,
                last_para_id,
            } => {
                let order = &before.get(story)?.order;
                let span = span(order, first_para_id, last_para_id);
                (!span.is_empty()).then(|| (story.clone(), span.to_vec()))
            }
            _ => None,
        })
        .collect();
    let baseline = Baseline {
        checksums,
        spans,
        sections,
    };
    Ok(Staged {
        changes,
        baseline,
        paragraphs,
    })
}

/// The authored properties of each section a step in `edits` sets or splits, by closing paragraph.
fn addressed_sections(doc: &EditingDoc, edits: &[EditStep]) -> BTreeMap<String, Value> {
    let addressed: Vec<&EditOperation> = edits
        .iter()
        .map(|step| &step.operation)
        .filter(|operation| {
            matches!(
                operation,
                EditOperation::SetSectionProperties { .. }
                    | EditOperation::InsertSectionBreakAfter { .. }
            )
        })
        .collect();
    if addressed.is_empty() {
        return BTreeMap::new();
    }
    let sections = doc.list_sections().unwrap_or_default();
    let body = doc.paragraphs("body").unwrap_or_default();
    addressed
        .into_iter()
        .filter_map(|operation| {
            let section = match operation {
                EditOperation::SetSectionProperties { section, .. } => sections
                    .iter()
                    .find(|entry| &entry.closing_paragraph_id == section),
                EditOperation::InsertSectionBreakAfter { target, .. } => {
                    let index = body
                        .iter()
                        .position(|paragraph| paragraph.para_id == target.para_id)?;
                    sections.iter().find(|entry| entry.last_paragraph > index)
                }
                _ => None,
            }?;
            Some((
                section.closing_paragraph_id.clone(),
                section.authored.clone(),
            ))
        })
        .collect()
}

/// Whether a step finds its target at apply time, so its receipt range names what it addressed.
fn resolves_its_target(step: &EditStep) -> bool {
    match &step.operation {
        EditOperation::InsertText { target, .. }
        | EditOperation::ReplaceText { target, .. }
        | EditOperation::DeleteText { target }
        | EditOperation::FormatText { target, .. } => matches!(target, TextTarget::Search { .. }),
        EditOperation::SetContentControlText { .. } => true,
        _ => false,
    }
}

/// The paragraphs a step names, as (story, session key).
fn named_paragraphs(step: &EditStep) -> Vec<(String, String)> {
    let paragraph = |target: &ParagraphTarget| (target.story.clone(), target.para_id.clone());
    match &step.operation {
        EditOperation::InsertText { target, .. }
        | EditOperation::ReplaceText { target, .. }
        | EditOperation::DeleteText { target }
        | EditOperation::FormatText { target, .. } => match target {
            TextTarget::Paragraph(target) => vec![paragraph(target)],
            TextTarget::Range(range) => vec![
                (range.story.clone(), range.start.para_id.clone()),
                (range.story.clone(), range.end.para_id.clone()),
            ],
            TextTarget::Search {
                within: SearchScope::Paragraph(target),
                ..
            } => vec![paragraph(target)],
            _ => Vec::new(),
        },
        EditOperation::InsertParagraphs { target, .. }
        | EditOperation::SetParagraphStyle { target, .. }
        | EditOperation::InsertSectionBreakAfter { target, .. } => vec![paragraph(target)],
        EditOperation::DeleteParagraphs {
            story,
            first_para_id,
            last_para_id,
        } => vec![
            (story.clone(), first_para_id.clone()),
            (story.clone(), last_para_id.clone()),
        ],
        _ => Vec::new(),
    }
}
