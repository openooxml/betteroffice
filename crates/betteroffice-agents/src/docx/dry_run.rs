use betteroffice_docx::{EditHistory, EditReceipt, EditRequest, EditSource};
use docx_edit::EditStep;

use super::changes::story_changes;
use super::{DocxAgentDocument, ProposalChange};
use crate::{DocumentToolError as Error, Result};

pub type DryRun = crate::dry_run::DryRun<ProposalChange, EditReceipt>;

impl DocxAgentDocument {
    /// Applies `edits` to a copy and says what changed, leaving the document as it is. Edits that
    /// applying refuses are refused here with the same error.
    /// Preview can also fail if a changed story exceeds the read limits before or after editing.
    pub fn dry_run(&self, edits: Vec<EditStep>) -> Result<DryRun> {
        let mut copy = self.document.fork();
        let request = EditRequest {
            expect_version: copy.version(),
            source: EditSource::Agent,
            history: EditHistory::None,
            steps: edits,
        };
        let application = match copy.apply_edits(&request)? {
            Ok(application) => application,
            Err(refusal) => return Err(Error::refusal(&self.document, refusal)?.placed()),
        };
        let changes = self.document.with_session(|doc, ids| {
            copy.with_session(|staged, staged_ids| -> Result<Vec<ProposalChange>> {
                let mut changes = Vec::new();
                for story in &application.changed_stories {
                    changes.extend(story_changes((doc, ids), (staged, staged_ids), story)?.2);
                }
                Ok(changes)
            })
        })?;
        Ok(DryRun {
            base_version: application.base_version.to_string(),
            would_apply: application.applied,
            changes,
            receipts: application.receipts,
        })
    }
}
