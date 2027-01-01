use betteroffice_docx::Document;

use super::changes::document_changes;
use super::{DocxAgentDocument, proposals};
use crate::checkpoint::refuse_shared;
use crate::{Checkpoint, DocxChanges, Restored, Result};

pub(super) struct State {
    document: Document,
    proposals: proposals::Store,
}

impl DocxAgentDocument {
    /// Keeps the document as it is now, with its proposals, for [`Self::restore`].
    pub fn checkpoint(&mut self) -> Result<Checkpoint> {
        refuse_shared(self.document.is_collaborative())?;
        self.checkpoints.room()?;
        self.document.remember_paragraph_ids();
        let (version, state) = (self.document.version(), self.state());
        Ok(self.checkpoints.add(version.to_string(), state))
    }

    /// Puts the document back as it was at a checkpoint, which stays.
    pub fn restore(&mut self, id: &str) -> Result<Restored> {
        refuse_shared(self.document.is_collaborative())?;
        let (_, earlier) = self.checkpoints.get(id)?;
        let (version, left) = (self.document.version(), self.state());
        self.document.replace_state(&earlier.document);
        self.proposals.revert(&earlier.proposals);
        self.reading = Default::default();
        Ok(Restored {
            version: self.document.version().to_string(),
            undo: self.checkpoints.leave(version.to_string(), left),
        })
    }

    pub fn discard_checkpoint(&mut self, id: &str) -> Result<()> {
        self.checkpoints.discard(id)
    }

    /// The paragraphs that are different now from a checkpoint, story by story in the order of the
    /// story IDs: the body, headers, footers, notes, text boxes and table cells. Section settings are
    /// not compared.
    /// Comparison is refused after `model_mut` until the document is saved and reopened.
    pub fn changes_since(&self, id: &str) -> Result<DocxChanges> {
        let (checkpoint, earlier) = self.checkpoints.get(id)?;
        let (changes, skipped) = earlier.document.with_session(|old, old_ids| {
            self.document
                .with_session(|new, new_ids| document_changes((old, old_ids), (new, new_ids)))
        })?;
        Ok(DocxChanges {
            since: checkpoint.version.clone(),
            version: self.document.version().to_string(),
            changes,
            skipped,
        })
    }

    fn state(&self) -> State {
        State {
            document: self.document.fork(),
            proposals: self.proposals.clone(),
        }
    }
}
