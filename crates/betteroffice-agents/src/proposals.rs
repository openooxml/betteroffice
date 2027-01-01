use serde::{Deserialize, Serialize};
use serde_json::json;

use crate::handles::names;
use crate::{DocumentToolError as Error, Result};

pub(crate) const MAX_PROPOSALS: usize = 64;

#[derive(Clone, Copy, Debug, PartialEq, Eq, Serialize, Deserialize)]
#[serde(rename_all = "camelCase")]
pub enum ProposalStatus {
    Pending,
    Accepted,
    Rejected,
}

#[derive(Clone, Debug, PartialEq, Eq, Serialize, Deserialize)]
#[serde(rename_all = "camelCase")]
pub struct Proposal<C> {
    pub id: String,
    pub author: String,
    pub note: String,
    pub status: ProposalStatus,
    /// Of the document it was made for.
    pub version: String,
    pub changes: Vec<C>,
    /// Whether a target changed since, so that it cannot be accepted.
    pub stale: bool,
    pub stale_refs: Vec<String>,
}

#[derive(Clone, Debug, PartialEq, Eq, Serialize, Deserialize)]
#[serde(rename_all = "camelCase")]
pub struct ProposalSummary {
    pub id: String,
    pub author: String,
    pub note: String,
    pub status: ProposalStatus,
    pub changes: usize,
    pub stale: bool,
    pub stale_refs: Vec<String>,
}

#[derive(Clone, Debug, PartialEq, Eq, Serialize, Deserialize)]
#[serde(rename_all = "camelCase")]
pub struct AcceptResult<R> {
    pub id: String,
    pub status: ProposalStatus,
    pub changes: usize,
    pub receipt: R,
    /// What to know about the comments of `accept_attributed`.
    #[serde(default, skip_serializing_if = "Option::is_none")]
    pub hint: Option<String>,
}

#[derive(Clone, Debug, PartialEq, Eq, Serialize, Deserialize)]
#[serde(rename_all = "camelCase")]
pub struct RejectResult {
    pub id: String,
    pub status: ProposalStatus,
}

/// Other text in the place of a match that `grep` gave.
#[derive(Clone, Debug, PartialEq, Eq, Serialize, Deserialize)]
#[serde(rename_all = "camelCase", deny_unknown_fields)]
pub struct MatchEdit {
    #[serde(rename = "match")]
    pub found: String,
    pub new_text: String,
}

impl<C> Proposal<C> {
    pub(crate) fn summary(&self) -> ProposalSummary {
        let mut units = 0;
        let short = self.note.chars().take_while(|c| {
            units += c.len_utf16();
            units <= 120
        });
        ProposalSummary {
            id: self.id.clone(),
            author: self.author.clone(),
            note: short.collect(),
            status: self.status,
            changes: self.changes.len(),
            stale: self.stale,
            stale_refs: self.stale_refs.clone(),
        }
    }

    pub(crate) fn pending(&self) -> Result<()> {
        let status = match self.status {
            ProposalStatus::Pending => return Ok(()),
            ProposalStatus::Accepted => "accepted",
            ProposalStatus::Rejected => "rejected",
        };
        Err(Error::new(
            "PROPOSAL_CLOSED",
            format!("Proposal is {status}."),
        ))
    }

    /// Pending and not stale, so the engine may accept it.
    pub(crate) fn fresh(self) -> Result<Self> {
        self.pending()?;
        if self.stale_refs.is_empty() {
            return Ok(self);
        }
        Err(stale(&self.stale_refs))
    }
}

pub(crate) fn closed() -> Error {
    Error::new("PROPOSAL_CLOSED", "Proposal is no longer pending.")
}

pub(crate) fn stale(refs: &[String]) -> Error {
    Error {
        details: Some(json!({ "refs": refs })),
        ..Error::new("STALE_TARGET", "Proposal targets changed.")
    }
}

pub(crate) fn limit() -> Error {
    Error::new(
        "PROPOSAL_LIMIT",
        "Reject or discard a pending proposal first.",
    )
}

pub(crate) fn validate(author: &str, note: Option<&str>, count: usize) -> Result<()> {
    if author.trim().is_empty()
        || author.contains(|c: char| c.is_control() || matches!(c, '\u{fffe}' | '\u{ffff}'))
        || author.encode_utf16().count() > 200
        || note.unwrap_or_default().encode_utf16().count() > 2000
        || !(1..=32).contains(&count)
    {
        return Err(Error::new(
            "INVALID_ARGUMENT",
            "Supply an author (1-200 characters), note (up to 2000), and 1-32 edits.",
        ));
    }
    Ok(())
}

#[derive(Clone)]
pub(crate) struct Store<C, D = String> {
    name: String,
    next_id: u64,
    pub held: Vec<Held<C, D>>,
}

#[derive(Clone)]
pub(crate) struct Held<C, D> {
    pub value: Proposal<C>,
    pub data: D,
}

impl<C, D> Default for Store<C, D> {
    fn default() -> Self {
        Self {
            name: names("proposal"),
            next_id: 0,
            held: Vec::new(),
        }
    }
}

impl<C, D> Store<C, D> {
    /// Takes the proposals of `earlier`; ids given out since are not given out again.
    pub fn revert(&mut self, earlier: &Self)
    where
        C: Clone,
        D: Clone,
    {
        self.held.clone_from(&earlier.held);
    }

    pub fn index(&self, id: &str) -> Result<usize> {
        self.held
            .iter()
            .position(|held| held.value.id == id)
            .ok_or_else(|| Error {
                details: Some(json!({ "id": id })),
                ..Error::new(
                    "UNKNOWN_PROPOSAL",
                    "Proposal missing. Stage a proposal first.",
                )
            })
    }

    pub fn get(&self, id: &str) -> Result<&Held<C, D>> {
        Ok(&self.held[self.index(id)?])
    }

    pub fn slot(&self, live: impl Fn(&D) -> bool) -> Result<Option<usize>> {
        if self.held.len() < MAX_PROPOSALS {
            return Ok(None);
        }
        self.held
            .iter()
            .position(|h| h.value.status != ProposalStatus::Pending || !live(&h.data))
            .map(Some)
            .ok_or_else(limit)
    }

    pub fn insert(
        &mut self,
        evict: Option<usize>,
        author: String,
        note: Option<String>,
        version: String,
        changes: Vec<C>,
        data: D,
    ) -> Proposal<C>
    where
        C: Clone,
    {
        if let Some(index) = evict {
            self.held.remove(index);
        }
        self.next_id += 1;
        let value = Proposal {
            id: format!("{}{}", self.name, self.next_id),
            author,
            note: note.unwrap_or_default(),
            status: ProposalStatus::Pending,
            version,
            changes,
            stale: false,
            stale_refs: Vec::new(),
        };
        self.held.push(Held {
            value: value.clone(),
            data,
        });
        value
    }

    pub fn reject(&mut self, id: &str, reject: impl FnOnce(&D) -> bool) -> Result<RejectResult>
    where
        D: Default,
    {
        let index = self.index(id)?;
        let held = &mut self.held[index];
        held.value.pending()?;
        if !reject(&held.data) {
            return Err(closed());
        }
        held.value.status = ProposalStatus::Rejected;
        held.data = D::default();
        Ok(RejectResult {
            id: id.to_owned(),
            status: held.value.status,
        })
    }

    pub fn discard(&mut self, id: &str, reject: impl FnOnce(&D)) -> Result<()> {
        let index = self.index(id)?;
        let held = self.held.remove(index);
        if held.value.status == ProposalStatus::Pending {
            reject(&held.data);
        }
        Ok(())
    }

    /// A replaced engine counts from the start again: older proposals let go of the id it reuses.
    pub fn forget(&mut self, reused: impl Fn(&D) -> bool)
    where
        D: Default,
    {
        for held in &mut self.held {
            if reused(&held.data) {
                held.data = D::default();
            }
        }
    }

    /// Closes the held proposal with `value`, its changes as they are now. An `outcome` nobody has
    /// seen is refused once and kept for the next review.
    pub fn accept<O: PartialEq, R>(
        &mut self,
        mut value: Proposal<C>,
        outcome: impl Fn(&C) -> O,
        apply: impl FnOnce(&D) -> Result<R>,
    ) -> Result<AcceptResult<R>> {
        let index = self.index(&value.id)?;
        let held = &mut self.held[index];
        let seen = held.value.changes.iter().map(&outcome);
        if !seen.eq(value.changes.iter().map(&outcome)) {
            held.value = value;
            return Err(Error::new(
                "STALE_TARGET",
                "The proposal would now change something else. Review it again.",
            ));
        }
        let receipt = apply(&held.data)?;
        value.status = ProposalStatus::Accepted;
        held.value = value;
        Ok(AcceptResult {
            id: held.value.id.clone(),
            status: held.value.status,
            changes: held.value.changes.len(),
            receipt,
            hint: None,
        })
    }
}
