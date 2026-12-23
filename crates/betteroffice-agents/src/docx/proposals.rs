use betteroffice_docx::{Document, EditApplication, EditHistory, EditRequest, EditSource};
use docx_edit::{EditStep, EditSuggestion};
use serde::ser::{Error as _, SerializeSeq};
use serde::{Deserialize, Serialize, Serializer};
use serde_json::{Value, json};

use super::DocxAgentDocument;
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
    #[serde(serialize_with = "serialize_steps")]
    pub edits: Vec<EditStep>,
}

fn serialize_steps<S: Serializer>(
    steps: &[EditStep],
    serializer: S,
) -> std::result::Result<S::Ok, S::Error> {
    let mut seq = serializer.serialize_seq(Some(steps.len()))?;
    for step in steps {
        let mut op = serde_json::to_value(&step.operation).map_err(S::Error::custom)?;
        let omit_text = |value: &mut Value| {
            if let Some(fields) = value.as_object_mut()
                && fields.contains_key("runs")
            {
                fields.remove("text");
            }
        };
        omit_text(&mut op);
        if let Some(paragraphs) = op.get_mut("paragraphs").and_then(Value::as_array_mut) {
            paragraphs.iter_mut().for_each(omit_text);
        }
        if let Some(expect) = &step.expect {
            op["expect"] = json!(expect);
        }
        if let Some(suggest) = &step.suggest {
            op["suggest"] = json!(suggest);
        }
        seq.serialize_element(&op)?;
    }
    seq.end()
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

#[derive(Default)]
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

impl DocxAgentDocument {
    pub fn propose(&mut self, request: ProposeRequest) -> Result<Proposal> {
        let ProposeRequest {
            author,
            note,
            edits,
        } = request;
        crate::proposals::validate(&author, note.as_deref(), edits.len())?;
        if edits.iter().any(|step| step.suggest.is_some()) {
            return Err(Error::new(
                "INVALID_ARGUMENT",
                "Accept with `tracked` instead of proposing suggestions.",
            ));
        }
        let slot = self.proposals.slot(|_| true)?;
        let mut fork = self.document.fork();
        let application = apply(&mut fork, edits.clone())?;
        let (baseline, changes) = baseline::stage(&self.document, fork, &edits, &application)?;
        let pending = Pending { edits, baseline };
        Ok(self.proposals.insert(slot, author, note, changes, pending))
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
                }
                Ok(())
            })?;
        }
        Ok(summaries)
    }

    pub fn review(&self, id: &str) -> Result<Proposal> {
        let held = self.proposals.get(id)?;
        Ok(Proposal {
            stale_refs: held.stale_refs(&self.document)?,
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

    fn preview(&self, proposal: Option<&str>) -> Result<Option<Document>> {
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
                let page_count = display.pages.len() as u32;
                if !(1..=page_count).contains(&page) {
                    return Err(Error {
                        details: Some(json!({ "pageCount": page_count })),
                        ..Error::new(
                            "PAGE_OUT_OF_RANGE",
                            format!("Choose a page from 1 to {page_count}."),
                        )
                    });
                }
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
