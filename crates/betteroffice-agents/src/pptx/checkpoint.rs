use pptx_edit::DeckSession;

use super::changes::{Snapshot, deck_changes};
use super::{PptxAgentPresentation, ProposalChange};
use crate::checkpoint::refuse_shared;
use crate::{Changes, Checkpoint, Restored, Result};

pub(super) struct State {
    session: DeckSession,
    proposals: crate::proposals::Store<ProposalChange>,
}

impl PptxAgentPresentation {
    /// Keeps the deck as it is now, with its proposals and undo history, for [`Self::restore`].
    /// Of the history, only what came after the last undo or redo that put something back.
    /// After such a step the checkpoint also omits all redo entries, including later ones.
    pub fn checkpoint(&mut self) -> Result<Checkpoint> {
        refuse_shared(self.presentation.is_collaborative())?;
        self.checkpoints.room()?;
        let (version, state) = (self.presentation.version(), self.state()?);
        Ok(self.checkpoints.add(version.to_string(), state))
    }

    /// Puts the deck back as it was at a checkpoint, which stays. Update observers of the
    /// presentation have to be registered again.
    /// Caret anchors from before the restore are unreliable.
    pub fn restore(&mut self, id: &str) -> Result<Restored> {
        refuse_shared(self.presentation.is_collaborative())?;
        let (_, earlier) = self.checkpoints.get(id)?;
        let (version, left) = (self.presentation.version(), self.state()?);
        self.presentation.replace_session(&earlier.session)?;
        self.proposals.revert(&earlier.proposals);
        self.reading = Default::default();
        Ok(Restored {
            version: self.presentation.version().to_string(),
            undo: self.checkpoints.leave(version.to_string(), left),
        })
    }

    pub fn discard_checkpoint(&mut self, id: &str) -> Result<()> {
        self.checkpoints.discard(id)
    }

    /// The slides, shapes, texts and notes that are different now from a checkpoint. Comments and
    /// the slide size are not compared.
    /// Both this method and [`Self::dry_run`] omit changes to the East Asian typeface alone.
    pub fn changes_since(&self, id: &str) -> Result<Changes<ProposalChange>> {
        let (checkpoint, earlier) = self.checkpoints.get(id)?;
        let before = Snapshot::read(&earlier.session)?;
        let after = Snapshot::read(&self.presentation.fork_session()?)?;
        Ok(Changes {
            since: checkpoint.version.clone(),
            version: self.presentation.version().to_string(),
            changes: deck_changes(&before, &after),
        })
    }

    fn state(&self) -> Result<State> {
        Ok(State {
            session: self.presentation.fork_session()?,
            proposals: self.proposals.clone(),
        })
    }
}
