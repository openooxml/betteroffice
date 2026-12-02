use ooxml_edit::{Checkpoint, CheckpointError, RestoreOutcome};
use xlsx_ops::Op;

use super::Workbook;
use crate::authority::HistoryMark;
use crate::{CalculationOptions, Error, Result};

pub(super) struct HistoryCheckpoint {
    depth: usize,
    local_top: Option<Vec<Op>>,
    shared: Option<HistoryMark>,
}

impl HistoryCheckpoint {
    fn stale(checkpoint: &Checkpoint) -> Error {
        Error::Checkpoint(CheckpointError::Stale {
            name: checkpoint.name().to_owned(),
        })
    }
}

impl Workbook {
    /// Names the current history position. Checkpoints end with the session and do not survive a
    /// reopen.
    pub fn checkpoint(&mut self, name: &str) -> Result<Checkpoint> {
        let checkpoint = Checkpoint::mint(name, self.version());
        let mark = if self.is_collaborative() {
            let authority = self.authority()?;
            HistoryCheckpoint {
                depth: authority.undo_depth(),
                local_top: None,
                shared: Some(authority.history_mark()),
            }
        } else {
            let (undo, _) = self.undo.recovery_stacks();
            HistoryCheckpoint {
                depth: undo.len(),
                local_top: undo.last().cloned(),
                shared: None,
            }
        };
        self.checkpoints.insert(checkpoint.id(), mark);
        Ok(checkpoint)
    }

    /// Undoes only this replica's own changes since `checkpoint`, as one redoable history step.
    /// Collaborators' edits stay; `overlapped` reports whether any of them touched what the
    /// restore changed back.
    pub fn restore(&mut self, checkpoint: &Checkpoint) -> Result<RestoreOutcome> {
        let (steps, overlapped) = self.steps_since(checkpoint)?;
        let options = CalculationOptions::default();
        let preserved_before = self.preserved_redo.len();
        let mut done = 0;
        while done < steps {
            match self.undo(options) {
                Ok(result) if result.applied => done += 1,
                Ok(_) => break,
                Err(error) => {
                    for _ in 0..done {
                        let _ = self.redo(options);
                    }
                    return Err(error);
                }
            }
        }
        if self.is_collaborative() {
            self.authority.get_mut()?.merge_redo(done);
        } else {
            self.undo.merge_redo(done);
            let preserved = self.preserved_redo.len() - preserved_before;
            if preserved == done && done > 1 {
                let mut tail = self.preserved_redo.split_off(preserved_before);
                tail.reverse();
                let mut merged = tail.remove(0);
                for entry in tail {
                    merged.after = entry.after;
                    merged.proposals_after = entry.proposals_after;
                }
                self.preserved_redo.push(merged);
            }
        }
        Ok(RestoreOutcome {
            version: self.version(),
            steps: done,
            overlapped,
            redo: None,
        })
    }

    pub fn discard(&mut self, checkpoint: &Checkpoint) {
        self.checkpoints.remove(&checkpoint.id());
    }

    fn steps_since(&self, checkpoint: &Checkpoint) -> Result<(usize, bool)> {
        let mark = self.checkpoints.get(&checkpoint.id()).ok_or_else(|| {
            Error::Checkpoint(CheckpointError::Unknown {
                name: checkpoint.name().to_owned(),
            })
        })?;
        if self.is_collaborative() != mark.shared.is_some() {
            return Err(HistoryCheckpoint::stale(checkpoint));
        }
        if let Some(shared) = &mark.shared {
            let authority = self.authority()?;
            let steps = authority
                .steps_since(shared)
                .ok_or_else(|| HistoryCheckpoint::stale(checkpoint))?;
            return Ok((steps, steps > 0 && authority.overlaps_since(shared)));
        }
        let (undo, _) = self.undo.recovery_stacks();
        let intact = match mark.depth {
            0 => true,
            depth => undo.get(depth - 1) == mark.local_top.as_ref(),
        };
        if undo.len() < mark.depth || !intact {
            return Err(HistoryCheckpoint::stale(checkpoint));
        }
        Ok((undo.len() - mark.depth, false))
    }
}
