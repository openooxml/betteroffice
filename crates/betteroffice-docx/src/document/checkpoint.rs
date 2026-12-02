use std::collections::BTreeMap;
use std::sync::Arc;

use docx_edit::SessionCheckpoint;
use docx_parse::serializer::S13ParagraphIds;
use ooxml_edit::{Checkpoint, CheckpointError, RestoreOutcome};

use super::{Dirty, Document, DocumentModel, SavedFields, SessionEdit};
use crate::{Error, Result};

/// The mutable state of a document at one version.
pub(super) struct Snapshot {
    nesting_depth: usize,
    model: Option<DocumentModel>,
    baseline: Option<SavedFields>,
    edits: Vec<SessionEdit>,
    session_checkpoint: Option<Arc<SessionCheckpoint>>,
    session_plan: Option<S13ParagraphIds>,
    authored_ids: BTreeMap<usize, (String, String)>,
    dirty: Dirty,
}

impl Drop for Snapshot {
    fn drop(&mut self) {
        let (model, baseline) = (self.model.take(), self.baseline.take());
        docx_parse::nesting::with_nesting_stack(self.nesting_depth, || drop((model, baseline)));
    }
}

impl Document {
    /// Names the current state. It holds a copy of the model and does not survive a reopen.
    /// A collaborative document refuses: its edits interleave with peers' and this document
    /// keeps no history to undo only its own.
    pub fn checkpoint(&mut self, name: &str) -> Result<Checkpoint> {
        let checkpoint = Checkpoint::mint(name, self.version());
        let snapshot = self.snapshot()?;
        self.checkpoints.insert(checkpoint.id(), snapshot);
        Ok(checkpoint)
    }

    /// Returns the document to the state `checkpoint` named, as one step. `redo` of the outcome
    /// is a checkpoint of the state it left, so the restore can be undone.
    pub fn restore(&mut self, checkpoint: &Checkpoint) -> Result<RestoreOutcome> {
        self.refuse_collaboration()?;
        if !self.checkpoints.contains_key(&checkpoint.id()) {
            return Err(Error::Checkpoint(CheckpointError::Unknown {
                name: checkpoint.name().to_owned(),
            }));
        }
        let left = self.checkpoint(&format!("{} (before restore)", checkpoint.name()))?;
        let target = &self.checkpoints[&checkpoint.id()];
        let (model, baseline, edits) = (
            target.model.clone(),
            target.baseline.clone(),
            target.edits.clone(),
        );
        let (session_checkpoint, session_plan, authored_ids, dirty) = (
            target.session_checkpoint.clone(),
            target.session_plan.clone(),
            target.authored_ids.clone(),
            target.dirty,
        );
        let steps = usize::from(checkpoint.version() != &self.version());
        docx_parse::nesting::with_nesting_stack(self.nesting_depth, || {
            self.model.0 = model;
            self.session_baseline = baseline;
        });
        self.session_edits = edits;
        self.session_checkpoint = session_checkpoint;
        self.session_plan = session_plan;
        self.authored_ids = authored_ids;
        self.dirty = dirty;
        self.generation += 1;
        Ok(RestoreOutcome {
            version: self.version(),
            steps,
            overlapped: false,
            redo: Some(left),
        })
    }

    pub fn discard(&mut self, checkpoint: &Checkpoint) {
        self.checkpoints.remove(&checkpoint.id());
    }

    fn refuse_collaboration(&self) -> Result<()> {
        if self.client_id.is_some() {
            return Err(Error::Checkpoint(CheckpointError::Unsupported {
                reason: "a collaborative document cannot restore a checkpoint without discarding \
                         collaborators' edits"
                    .to_owned(),
            }));
        }
        Ok(())
    }

    fn snapshot(&self) -> Result<Snapshot> {
        self.refuse_collaboration()?;
        Ok(docx_parse::nesting::with_nesting_stack(
            self.nesting_depth,
            || Snapshot {
                nesting_depth: self.nesting_depth,
                model: self.model.0.clone(),
                baseline: self.session_baseline.clone(),
                edits: self.session_edits.clone(),
                session_checkpoint: self.session_checkpoint.clone(),
                session_plan: self.session_plan.clone(),
                authored_ids: self.authored_ids.clone(),
                dirty: self.dirty,
            },
        ))
    }
}
