use std::fmt;
use std::sync::atomic::{AtomicU64, Ordering};

use serde::{Deserialize, Serialize};

use crate::DocumentVersion;

static CHECKPOINT_SEQUENCE: AtomicU64 = AtomicU64::new(1);

/// A named point in one open session's history. It does not survive a reopen.
#[derive(Clone, Debug, Deserialize, Eq, PartialEq, Serialize)]
#[serde(rename_all = "camelCase")]
pub struct Checkpoint {
    id: u64,
    name: String,
    version: DocumentVersion,
}

impl Checkpoint {
    /// A checkpoint with a process-unique id, taken at `version`.
    pub fn mint(name: &str, version: DocumentVersion) -> Self {
        Self {
            id: CHECKPOINT_SEQUENCE.fetch_add(1, Ordering::Relaxed),
            name: name.to_owned(),
            version,
        }
    }

    pub fn id(&self) -> u64 {
        self.id
    }

    pub fn name(&self) -> &str {
        &self.name
    }

    /// The document version when the checkpoint was taken.
    pub fn version(&self) -> &DocumentVersion {
        &self.version
    }
}

/// What a restore did.
#[derive(Clone, Debug, Deserialize, Eq, PartialEq, Serialize)]
#[serde(rename_all = "camelCase")]
pub struct RestoreOutcome {
    /// The document version after the restore.
    pub version: DocumentVersion,
    /// History steps undone; zero when nothing changed since the checkpoint. A format that
    /// restores whole states reports one.
    pub steps: usize,
    /// A collaborator edited something the restore changed back.
    pub overlapped: bool,
    /// Where the format has no redo, a checkpoint of the state before the restore.
    #[serde(default, skip_serializing_if = "Option::is_none")]
    pub redo: Option<Checkpoint>,
}

/// Why a checkpoint could not be restored.
#[derive(Clone, Debug, Deserialize, Eq, PartialEq, Serialize)]
#[serde(rename_all = "camelCase", tag = "kind")]
pub enum CheckpointError {
    /// Discarded, or taken in another session.
    Unknown { name: String },
    /// History moved below the checkpoint: it was undone past, cleared or rewritten.
    Stale { name: String },
    /// This document cannot restore here.
    Unsupported { reason: String },
}

impl fmt::Display for CheckpointError {
    fn fmt(&self, f: &mut fmt::Formatter<'_>) -> fmt::Result {
        match self {
            Self::Unknown { name } => write!(f, "checkpoint {name:?} is discarded or unknown"),
            Self::Stale { name } => write!(f, "history moved below checkpoint {name:?}"),
            Self::Unsupported { reason } => f.write_str(reason),
        }
    }
}

impl std::error::Error for CheckpointError {}
