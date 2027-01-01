use std::collections::HashSet;

use betteroffice_docx::{Document, EditApplication, EditHistory, EditRequest, EditSource};
use docx_edit::{EditStep, EditSuggestion};
use serde::{Deserialize, Serialize};
use serde_json::json;

use super::{DocxAgentDocument, Edit};
use crate::reading::utf16;
use crate::{DocumentToolError as Error, Result};

mod baseline;
use baseline::Baseline;

pub use crate::proposals::{ProposalStatus, ProposalSummary, RejectResult};

pub type Proposal = crate::proposals::Proposal<ProposalChange>;
pub(super) type Store = crate::proposals::Store<ProposalChange, Pending>;

#[derive(Clone, Debug, PartialEq, Eq, Serialize, Deserialize)]
#[serde(rename_all = "camelCase", deny_unknown_fields)]
pub struct ProposeRequest {
    pub author: String,
    #[serde(default, skip_serializing_if = "Option::is_none")]
    pub note: Option<String>,
    pub edits: Vec<Edit>,
}

#[derive(Clone, Copy, Debug, PartialEq, Eq, Serialize, Deserialize)]
#[serde(rename_all = "camelCase")]
pub enum ProposalChangeKind {
    /// Other text. Its formatting may differ too, which only the preview shows.
    Changed,
    /// The same text with other formatting.
    Formatted,
    Inserted,
    Deleted,
}

#[derive(Clone, Debug, PartialEq, Eq, Serialize, Deserialize)]
#[serde(rename_all = "camelCase")]
pub struct ProposalChange {
    #[serde(rename = "ref")]
    pub reference: String,
    /// Of a paragraph that a proposal changes, when it was made.
    #[serde(default, skip_serializing_if = "Option::is_none")]
    pub revision: Option<u32>,
    pub kind: ProposalChangeKind,
    pub story: String,
    /// Counted from 1 in the current document; an inserted paragraph's in the proposed one.
    pub paragraph: usize,
    pub start: usize,
    pub old_text: String,
    pub new_text: String,
}

#[derive(Clone, Debug, Default, PartialEq, Eq, Serialize, Deserialize)]
#[serde(rename_all = "camelCase", deny_unknown_fields)]
pub struct AcceptOptions {
    #[serde(default)]
    pub tracked: bool,
    #[serde(default, skip_serializing_if = "Option::is_none")]
    pub date: Option<String>,
}

#[derive(Clone, Debug, PartialEq, Eq, Serialize, Deserialize)]
#[serde(rename_all = "camelCase")]
pub struct AcceptResult {
    pub id: String,
    pub status: ProposalStatus,
    pub tracked: bool,
    pub changes: usize,
}

#[cfg(feature = "raster")]
#[derive(Clone, Debug, PartialEq, Eq, Serialize, Deserialize)]
#[serde(rename_all = "camelCase")]
pub struct RenderedPage {
    #[serde(skip)]
    pub png: Vec<u8>,
    pub page: u32,
    pub page_count: u32,
    pub width: u32,
    pub height: u32,
    pub warnings: Vec<String>,
}

#[derive(Clone, Default)]
pub(super) struct Pending {
    edits: Vec<EditStep>,
    baseline: Baseline,
}

impl crate::proposals::Held<ProposalChange, Pending> {
    fn stale_refs(&self, document: &Document) -> Result<Vec<String>> {
        if self.value.status != ProposalStatus::Pending {
            return Ok(Vec::new());
        }
        document.with_session(|doc, ids| {
            self.data
                .baseline
                .stale(&mut baseline::Current::new(doc, ids))
        })
    }

    fn check(&self, document: &Document) -> Result<()> {
        self.value.pending()?;
        let refs = self.stale_refs(document)?;
        if refs.is_empty() {
            return Ok(());
        }
        Err(Error {
            details: Some(json!({ "refs": refs })),
            ..Error::new("STALE_TARGET", "Target text or formatting changed.")
        })
    }
}

fn apply(document: &mut Document, steps: Vec<EditStep>) -> Result<EditApplication> {
    let request = EditRequest {
        expect_version: document.version(),
        source: EditSource::Agent,
        history: EditHistory::Separate,
        steps,
    };
    let application = match document.apply_edits(&request)? {
        Ok(application) => application,
        Err(refusal) => return Err(Error::refusal(document, refusal)?),
    };
    if !application.applied {
        return Err(Error::new("NO_CHANGE", "The edits change nothing."));
    }
    Ok(application)
}

fn touch(one: &ProposalChange, other: &ProposalChange) -> bool {
    let end = |change: &ProposalChange| change.start + utf16(&change.old_text);
    (&one.story, &one.reference) == (&other.story, &other.reference)
        && one.start <= end(other)
        && other.start <= end(one)
}

impl DocxAgentDocument {
    pub fn propose(&mut self, request: ProposeRequest) -> Result<Proposal> {
        let ProposeRequest {
            author,
            note,
            edits,
        } = request;
        crate::proposals::validate(&author, note.as_deref(), edits.len())?;
        let suggests = |edit: &Edit| matches!(edit, Edit::Step(step) if step.suggest.is_some());
        if edits.iter().any(suggests) {
            return Err(Error::new(
                "INVALID_ARGUMENT",
                "Accept with `tracked` instead of proposing suggestions.",
            ));
        }
        let slot = self.proposals.slot(|_| true)?;
        let stories = edits.iter().filter_map(|edit| match edit {
            Edit::Match(edit) => Some(self.matches.get(&edit.found)?.story),
            _ => None,
        });
        let stories: HashSet<_> = stories.collect();
        if stories.len() > 1 {
            let stories: Vec<_> = stories.iter().map(String::as_str).collect();
            // A story that is gone is refused by the edit that names it.
            let _ = self.reading().index_of(&self.document, Some(&stories));
            self.read_revisions(stories)?;
        }
        let (mut steps, mut told, mut units) = (Vec::new(), Vec::new(), 0);
        for (index, edit) in edits.into_iter().enumerate() {
            let at = format!("/edits/{index}");
            let (step, change) = self
                .step(edit, &mut units)
                .map_err(|error| error.under(&at))?;
            let mut others = told.iter().flatten();
            if change
                .as_ref()
                .is_some_and(|own| others.any(|one| touch(one, own)))
            {
                let message = "The edits must have places of their own that do not touch.";
                return Err(Error::new("OVERLAPPING_EDITS", message).at(at));
            }
            steps.push(step);
            told.push(change);
        }
        let mut fork = self.document.fork();
        let application = apply(&mut fork, steps.clone()).map_err(Error::placed)?;
        let (baseline, mut changes) = baseline::stage(&self.document, fork, &steps, &application)?;
        if let Some(told) = told.into_iter().collect() {
            changes = told;
        }
        for change in &mut changes {
            if change.kind != ProposalChangeKind::Inserted && change.revision.is_none() {
                change.revision = Some(self.revision(&change.story, &change.reference)?);
            }
        }
        let pending = Pending {
            edits: steps,
            baseline,
        };
        let version = self.document.version().to_string();
        Ok(self
            .proposals
            .insert(slot, author, note, version, changes, pending))
    }

    pub fn list_proposals(&self) -> Result<Vec<ProposalSummary>> {
        let held = &self.proposals.held;
        let mut summaries: Vec<_> = held.iter().map(|h| h.value.summary()).collect();
        if held
            .iter()
            .any(|h| h.value.status == ProposalStatus::Pending)
        {
            self.document.with_session(|doc, ids| -> Result<()> {
                let mut current = baseline::Current::new(doc, ids);
                for (held, summary) in held.iter().zip(&mut summaries) {
                    summary.stale_refs = held.data.baseline.stale(&mut current)?;
                    summary.stale = !summary.stale_refs.is_empty();
                }
                Ok(())
            })?;
        }
        Ok(summaries)
    }

    pub fn review(&self, id: &str) -> Result<Proposal> {
        let held = self.proposals.get(id)?;
        let stale_refs = held.stale_refs(&self.document)?;
        Ok(Proposal {
            stale: !stale_refs.is_empty(),
            stale_refs,
            ..held.value.clone()
        })
    }

    pub fn accept(&mut self, id: &str, options: &AcceptOptions) -> Result<AcceptResult> {
        let index = self.proposals.index(id)?;
        let held = &mut self.proposals.held[index];
        held.check(&self.document)?;
        let mut steps = held.data.edits.clone();
        if options.tracked {
            let suggest = EditSuggestion {
                author: held.value.author.clone(),
                date: tracked_date(options.date.as_deref().unwrap_or_default())?,
            };
            for step in &mut steps {
                step.suggest = Some(suggest.clone());
            }
        } else if options.date.is_some() {
            return Err(Error::new(
                "INVALID_ARGUMENT",
                "A date requires tracked acceptance.",
            ));
        }
        apply(&mut self.document, steps)?;
        held.value.status = ProposalStatus::Accepted;
        held.data = Pending::default();
        Ok(AcceptResult {
            id: id.to_owned(),
            status: held.value.status,
            tracked: options.tracked,
            changes: held.value.changes.len(),
        })
    }

    pub fn reject(&mut self, id: &str) -> Result<RejectResult> {
        self.proposals.reject(id, |_| true)
    }

    pub fn discard(&mut self, id: &str) -> Result<()> {
        self.proposals.discard(id, |_| {})
    }

    pub(super) fn preview(&self, proposal: Option<&str>) -> Result<Option<Document>> {
        let Some(id) = proposal else {
            return Ok(None);
        };
        let held = self.proposals.get(id)?;
        held.check(&self.document)?;
        let mut fork = self.document.fork();
        apply(&mut fork, held.data.edits.clone())?;
        Ok(Some(fork))
    }

    pub fn export(&self, proposal: Option<&str>) -> Result<Vec<u8>> {
        let fork = self.preview(proposal)?;
        Ok(fork.as_ref().unwrap_or(&self.document).save()?)
    }

    #[cfg(feature = "raster")]
    pub fn render(&self, page: u32, proposal: Option<&str>) -> Result<RenderedPage> {
        let fork = self.preview(proposal)?;
        let index = page.saturating_sub(1) as usize;
        fork.as_ref().unwrap_or(&self.document).with_render_layout(
            |layout| Ok(layout.display(&|i| i == index)),
            |display, paint| {
                super::render_around::page_surface(&display, page)?;
                let page_count = display.pages.len() as u32;
                let rendered = paint(&display, index, 1.0)?;
                let (width, height) = crate::crop::png_size(&rendered.bytes)
                    .ok_or_else(|| Error::engine("invalid PNG header"))?;
                Ok(RenderedPage {
                    warnings: super::render_around::warnings(&rendered),
                    png: rendered.bytes,
                    page,
                    page_count,
                    width,
                    height,
                })
            },
        )
    }
}

fn tracked_date(date: &str) -> Result<String> {
    let time = if date.len() == 10 { "T00:00:00Z" } else { "" };
    docx_edit::compare::normalize_date(&format!("{date}{time}")).map_err(|_| {
        Error::new(
            "INVALID_ARGUMENT",
            "Tracked acceptance requires an ISO date.",
        )
    })
}
