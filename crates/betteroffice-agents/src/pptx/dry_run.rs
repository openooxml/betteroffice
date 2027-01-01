use betteroffice_pptx::{EditHistory, EditReceipt, EditRequest, EditSource, EditStep};

use super::changes::{Snapshot, deck_changes};
use super::{PptxAgentPresentation, ProposalChange};
use crate::{DocumentToolError as Error, Result};

pub type DryRun = crate::dry_run::DryRun<ProposalChange, EditReceipt>;

impl PptxAgentPresentation {
    /// Applies `edits` to a copy and says what changed, leaving the deck as it is. Edits that
    /// applying refuses are refused here with the same error.
    pub fn dry_run(&self, edits: Vec<EditStep>) -> Result<DryRun> {
        let deck = &self.presentation;
        let copy = deck.fork_session()?;
        let before = Snapshot::read(&copy)?;
        let request = EditRequest {
            expect_version: copy.version(),
            source: EditSource::Agent,
            history: EditHistory::None,
            steps: edits,
        };
        let application = copy
            .apply_edits(&request)
            .map_err(betteroffice_pptx::Error::from)?
            .map_err(|refusal| Error::from(refusal).placed())?;
        let changes = if application.applied {
            deck_changes(&before, &Snapshot::read(&copy)?)
        } else {
            Vec::new()
        };
        Ok(DryRun {
            base_version: deck.version().to_string(),
            would_apply: application.applied,
            changes,
            receipts: application.receipts,
        })
    }
}
