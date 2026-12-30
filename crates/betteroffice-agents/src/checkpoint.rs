use std::hash::{BuildHasher, Hasher, RandomState};

use serde::{Deserialize, Serialize};
use serde_json::json;

use crate::{DocumentToolError, Result};

const MAX_CHECKPOINTS: usize = 16;

/// A state of an open file that can be put back. It ends with the open file.
#[derive(Clone, Debug, PartialEq, Eq, Serialize, Deserialize)]
#[serde(rename_all = "camelCase")]
pub struct Checkpoint {
    pub id: String,
    pub version: String,
}

/// A file whose state was put back.
#[derive(Clone, Debug, PartialEq, Eq, Serialize, Deserialize)]
#[serde(rename_all = "camelCase")]
pub struct Restored {
    /// New: versions from before do not become valid again.
    pub version: String,
    /// The state that was left. The next restore drops it.
    pub undo: Checkpoint,
}

/// What is different now from a checkpoint.
#[derive(Clone, Debug, PartialEq, Eq, Serialize, Deserialize)]
#[serde(rename_all = "camelCase")]
pub struct Changes<C> {
    /// The version at the checkpoint.
    pub since: String,
    pub version: String,
    pub changes: Vec<C>,
}

/// Paragraph changes since a Word checkpoint.
#[derive(Clone, Debug, PartialEq, Eq, Serialize, Deserialize)]
#[serde(rename_all = "camelCase")]
pub struct DocxChanges {
    pub since: String,
    pub version: String,
    pub changes: Vec<crate::docx::ProposalChange>,
    /// Changed stories that could not be read in one or both states.
    #[serde(default, skip_serializing_if = "Vec::is_empty")]
    pub skipped: Vec<String>,
}

pub(crate) struct Checkpoints<S> {
    /// Keeps ids of an earlier process from naming a state of this one.
    scope: u64,
    next_id: u64,
    held: Vec<(Checkpoint, S)>,
    left: Option<(Checkpoint, S)>,
}

impl<S> Default for Checkpoints<S> {
    fn default() -> Self {
        Self {
            scope: RandomState::new().build_hasher().finish(),
            next_id: 0,
            held: Vec::new(),
            left: None,
        }
    }
}

impl<S> Checkpoints<S> {
    fn mint(&mut self, version: String) -> Checkpoint {
        self.next_id += 1;
        Checkpoint {
            id: format!("checkpoint{}-{:016x}", self.next_id, self.scope),
            version,
        }
    }

    pub fn room(&self) -> Result<()> {
        if self.held.len() < MAX_CHECKPOINTS {
            return Ok(());
        }
        Err(DocumentToolError::new(
            "CHECKPOINT_LIMIT",
            "Discard a checkpoint first.",
        ))
    }

    pub fn add(&mut self, version: String, state: S) -> Checkpoint {
        let checkpoint = self.mint(version);
        self.held.push((checkpoint.clone(), state));
        checkpoint
    }

    /// Keeps the state a restore left, in place of the one the restore before it left.
    pub fn leave(&mut self, version: String, state: S) -> Checkpoint {
        let checkpoint = self.mint(version);
        self.left = Some((checkpoint.clone(), state));
        checkpoint
    }

    pub fn get(&self, id: &str) -> Result<&(Checkpoint, S)> {
        let mut all = self.held.iter().chain(&self.left);
        all.find(|(checkpoint, _)| checkpoint.id == id)
            .ok_or_else(|| unknown(id))
    }

    pub fn discard(&mut self, id: &str) -> Result<()> {
        if self.left.take_if(|(left, _)| left.id == id).is_some() {
            return Ok(());
        }
        let mut held = self.held.iter();
        let index = held.position(|(checkpoint, _)| checkpoint.id == id);
        self.held.remove(index.ok_or_else(|| unknown(id))?);
        Ok(())
    }
}

fn unknown(id: &str) -> DocumentToolError {
    DocumentToolError {
        details: Some(json!({ "id": id })),
        ..DocumentToolError::new(
            "UNKNOWN_CHECKPOINT",
            "Checkpoint missing. Take a checkpoint of this open file first.",
        )
    }
}

/// A whole state would take other people's edits back too.
pub(crate) fn refuse_shared(shared: bool) -> Result<()> {
    if !shared {
        return Ok(());
    }
    Err(DocumentToolError::new(
        "SHARED_FILE",
        "Checkpoints are not available while other people edit the file: going back would drop \
         their edits. Undo your own changes one by one instead.",
    ))
}
