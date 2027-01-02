use std::collections::{HashMap, HashSet};
use std::ops::Range;

use betteroffice_pptx::{
    EditHistory, EditRequest, EditSource, EditStep, Presentation, Proposal as EngineProposal,
    ProposalRequest, TextGuard, TextRange, TextTarget,
};
use serde::de::Error as _;
use serde::{Deserialize, Deserializer, Serialize};
use serde_json::{Value, from_value, json};

use super::PptxAgentPresentation;
use crate::proposals::{MAX_PROPOSALS, closed, limit, validate};
use crate::reading::utf16;
use crate::{DocumentToolError as Error, Result};

pub use crate::proposals::{MatchEdit, ProposalStatus, ProposalSummary, RejectResult};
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
    /// The texts with a match that was replaced. Other edits count as a change of their slide.
    pub changed_stories: usize,
}

/// A match that `grep` gave: the change its edit makes, still without the new text.
#[derive(Clone)]
pub(super) struct Found {
    pub version: String,
    /// In its story, where `change.start` counts in its paragraph.
    pub range: TextRange,
    pub change: ProposalChange,
}

#[expect(
    clippy::large_enum_variant,
    reason = "a proposal holds at most 32 edits"
)]
#[derive(Clone, Debug, PartialEq, Serialize)]
#[serde(untagged)]
pub enum Edit {
    Match(MatchEdit),
    Typed(ProposalEdit),
}

impl From<ProposalEdit> for Edit {
    fn from(edit: ProposalEdit) -> Self {
        Self::Typed(edit)
    }
}

impl<'de> Deserialize<'de> for Edit {
    fn deserialize<D: Deserializer<'de>>(deserializer: D) -> std::result::Result<Self, D::Error> {
        let edit = Value::deserialize(deserializer)?;
        let read = if edit.get("type").is_none() && edit.get("match").is_some() {
            from_value(edit).map(Self::Match)
        } else {
            from_value(edit).map(Self::Typed)
        };
        read.map_err(D::Error::custom)
    }
}

#[derive(Clone, Debug, PartialEq, Serialize, Deserialize)]
#[serde(rename_all = "camelCase", deny_unknown_fields)]
pub struct ProposeRequest {
    pub author: String,
    #[serde(default, skip_serializing_if = "Option::is_none")]
    pub note: Option<String>,
    /// The places of typed edits are those the edits before them leave.
    pub edits: Vec<Edit>,
}

#[derive(Clone, Debug, PartialEq, Eq, Serialize, Deserialize)]
#[serde(rename_all = "camelCase")]
pub struct ProposalChange {
    #[serde(rename = "ref")]
    pub reference: String,
    /// Counted from 1 in the proposed deck; a deleted slide's in the current one.
    pub slide: usize,
    /// Of a match, where a proposal holds no typed edits: `start` counts in the paragraph `ref`.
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

/// Puts `text` in the place of `range` in `units`, and says what the engine takes: whole
/// characters, where a place inside of one moves to its front.
fn replaced(units: &mut Vec<u16>, range: Range<u32>, text: &str) -> Range<u32> {
    let inside = |at: u32| {
        let unit = units.get(at as usize);
        u32::from(unit.is_some_and(|unit| (0xdc00..0xe000).contains(unit)))
    };
    let start = range.start - inside(range.start);
    let end = if range.is_empty() {
        start
    } else {
        range.end + inside(range.end)
    };
    if start <= end && end as usize <= units.len() {
        units.splice(start as usize..end as usize, text.encode_utf16());
    }
    start..end
}

/// Whether a proposal holds matches only. Its changes are told as they were given.
fn of_matches(changes: &[ProposalChange]) -> bool {
    !changes.is_empty() && changes.iter().all(|change| !change.story.is_empty())
}

impl PptxAgentPresentation {
    fn found(&self, edit: &MatchEdit, version: &str) -> Result<Found> {
        let mut found = self.matches.get(&edit.found).ok_or_else(|| {
            let message =
                "No such match in this document, or it is too long ago. Copy `match` from grep.";
            Error::new("UNKNOWN_MATCH", message).at("/match".into())
        })?;
        if found.version != version {
            let message = "The presentation changed. Search again.";
            return Err(Error::new("STALE_TARGET", message).at("/match".into()));
        }
        let refused = |c: char| c < ' ' && c != '\t' || c == '\u{fffc}';
        if edit.new_text.contains(refused) || utf16(&edit.new_text) > 16_000 {
            let message = "newText must be plain text in one paragraph, of up to 16000 characters.";
            return Err(Error::new("INVALID_ARGUMENT", message).at("/newText".into()));
        }
        found.change.new_text.clone_from(&edit.new_text);
        Ok(found)
    }

    /// Refuses what saving could not keep, such as another text in a date field. The proposals of
    /// the engine take it.
    fn validate_matches(&self, found: &[Option<Found>]) -> Result<()> {
        let found = found.iter().enumerate();
        let found = found.filter_map(|(index, found)| Some((index, found.as_ref()?)));
        let (places, steps): (Vec<_>, Vec<_>) = found
            .map(|(index, found)| {
                let step = EditStep::ReplaceText {
                    target: TextTarget::Range(found.range.clone()),
                    text: found.change.new_text.clone(),
                    expect: Some(TextGuard {
                        text: found.change.old_text.clone(),
                    }),
                };
                (index, step)
            })
            .unzip();
        if steps.is_empty() {
            return Ok(());
        }
        let request = EditRequest {
            expect_version: self.presentation.version(),
            source: EditSource::Agent,
            history: EditHistory::None,
            steps,
        };
        let checked = self.presentation.validate_edits(&request)?;
        checked.map(drop).map_err(|refusal| {
            let step = refusal.failure.step_index;
            let place = step.and_then(|step| places.get(step as usize));
            let error = Error::from(refusal);
            match place {
                Some(index) => error.at(format!("/edits/{index}")),
                None => error,
            }
        })
    }

    /// The edits as the engine takes them, and the changes of a proposal that holds matches only.
    /// The engine makes one edit after the other, so a match moves by what the edits before it add
    /// in front of it.
    fn engine_edits(
        &self,
        edits: Vec<Edit>,
        version: &str,
    ) -> Result<(Vec<ProposalEdit>, Option<Vec<ProposalChange>>)> {
        let found = edits.iter().enumerate().map(|(index, edit)| match edit {
            Edit::Match(edit) => {
                let found = self.found(edit, version);
                found
                    .map(Some)
                    .map_err(|error| error.under(&format!("/edits/{index}")))
            }
            Edit::Typed(_) => Ok(None),
        });
        let found = found.collect::<Result<Vec<_>>>()?;
        self.validate_matches(&found)?;
        let mut texts = HashMap::new();
        for one in found.iter().flatten() {
            let story = &one.range.story_id;
            if !texts.contains_key(story) {
                texts.insert(story.clone(), self.units(story)?);
            }
        }
        let places = found.into_iter().map(|found| {
            let Found { range, change, .. } = found?;
            Some((range.start..range.end, change))
        });
        let mut places: Vec<_> = places.collect();
        let changes: Option<Vec<_>> = places
            .iter()
            .map(|place| Some(place.as_ref()?.1.clone()))
            .collect();
        let mut taken = Vec::new();
        for (index, edit) in edits.into_iter().enumerate() {
            let edit = match (edit, &places[index]) {
                (Edit::Match(edit), Some((place, change))) => ProposalEdit::ReplaceText {
                    story_id: change.story.clone(),
                    start: place.start,
                    end: place.end,
                    text: edit.new_text,
                    style: None,
                },
                (Edit::Typed(edit), _) => edit,
                (Edit::Match(_), None) => unreachable!("every match has its place"),
            };
            let (story, range, added) = match &edit {
                ProposalEdit::ReplaceText {
                    story_id,
                    start,
                    end,
                    text,
                    ..
                } => {
                    let units = texts.get_mut(story_id);
                    let range = units.map(|units| replaced(units, *start..*end, text));
                    (story_id, range.unwrap_or(*start..*end), utf16(text) as u32)
                }
                ProposalEdit::SetStoryParagraphs { story_id, .. } => (story_id, 0..u32::MAX, 0),
                _ => {
                    taken.push(edit);
                    continue;
                }
            };
            for (other, place) in places.iter_mut().enumerate() {
                let Some((place, change)) = place.as_mut().filter(|_| other != index) else {
                    continue;
                };
                if change.story != *story {
                    continue;
                }
                let insertion = range.is_empty() && place.contains(&range.start);
                if insertion && place.start < range.start
                    || !range.is_empty() && place.start < range.end && range.start < place.end
                {
                    return Err(Error {
                        details: Some(json!({ "storyId": story })),
                        ..Error::new(
                            "OVERLAPPING_EDITS",
                            "The edits must have places of their own.",
                        )
                    }
                    .at(format!("/edits/{}", index.max(other))));
                }
                if range.end <= place.start {
                    let length = place.end - place.start;
                    place.start = place.start - (range.end - range.start) + added;
                    place.end = place.start + length;
                }
            }
            if let Some((place, _)) = &mut places[index] {
                place.end = place.start + added;
            }
            taken.push(edit);
        }
        Ok((taken, changes))
    }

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
        let (edits, given) = self.engine_edits(edits, &version)?;
        let proposal = deck.propose(ProposalRequest {
            agent_id: author.clone(),
            note: note.clone(),
            edits,
        })?;
        let id = proposal.id.clone();
        let changes = given.map_or_else(|| changes(deck, proposal), Ok);
        let changes = changes.inspect_err(|_| {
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
            if !value.stale && !of_matches(&value.changes) {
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
        let stories = value.changes.iter().map(|change| &change.story);
        let stories: HashSet<_> = stories.filter(|story| !story.is_empty()).collect();
        let changed_stories = stories.len();
        self.proposals.accept(value, outcome, |engine| {
            Ok(Receipt {
                applied: apply(deck, engine)?,
                version: deck.version().to_string(),
                changed_slides,
                changed_stories,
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
