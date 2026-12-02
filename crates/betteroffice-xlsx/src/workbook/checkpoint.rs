use ooxml_edit::{Checkpoint, CheckpointError, RestoreOutcome};

use super::Workbook;
use crate::authority::HistoryMark;
use crate::{CalculationOptions, Error, Result};

pub(super) struct HistoryCheckpoint {
    depth: usize,
    entry: Option<u64>,
    epoch: u64,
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
                entry: None,
                epoch: 0,
                shared: Some(authority.history_mark()),
            }
        } else {
            let depth = self.undo.undo_depth();
            HistoryCheckpoint {
                depth,
                entry: depth
                    .checked_sub(1)
                    .and_then(|i| self.undo.undo_entry_id(i)),
                epoch: self.undo.epoch(),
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
        let depth = self.undo.undo_depth();
        let intact = match mark.depth {
            0 => true,
            n => self.undo.undo_entry_id(n - 1) == mark.entry,
        };
        if self.undo.epoch() != mark.epoch || depth < mark.depth || !intact {
            return Err(HistoryCheckpoint::stale(checkpoint));
        }
        Ok((depth - mark.depth, false))
    }
}

#[cfg(test)]
mod tests {
    use super::super::AuthoritySlot;
    use super::*;
    use crate::authority::WorkbookAuthority;
    use crate::{CellInput, CellRef, SheetId};

    fn source() -> Vec<u8> {
        let model = crate::WorkbookModel::default();
        let mut model = model;
        model.sheets.push(crate::Sheet::new("Data"));
        ooxml_opc::rezip_parts(&xlsx_parse::serialize_workbook(&model).unwrap()).unwrap()
    }

    fn edit(workbook: &mut Workbook, input: &str) {
        let input = CellInput {
            cell: CellRef::parse_a1("A1").unwrap(),
            input: input.into(),
        };
        workbook
            .edit_cells(SheetId(0), &[input], CalculationOptions::default())
            .unwrap();
    }

    fn assert_stale(workbook: &mut Workbook, checkpoint: &Checkpoint) {
        assert!(matches!(
            workbook.restore(checkpoint),
            Err(Error::Checkpoint(CheckpointError::Stale { .. }))
        ));
    }

    #[test]
    fn cleared_standalone_history_makes_an_empty_checkpoint_stale() {
        let mut workbook = Workbook::open(&source()).unwrap();
        let checkpoint = workbook.checkpoint("empty").unwrap();
        edit(&mut workbook, "1");
        workbook.undo.clear();
        edit(&mut workbook, "2");
        assert_stale(&mut workbook, &checkpoint);
    }

    #[test]
    fn a_replaced_authority_makes_a_collaborative_checkpoint_stale() {
        let mut workbook = Workbook::open_collaborative(&source(), 101).unwrap();
        let checkpoint = workbook.checkpoint("empty").unwrap();
        let replacement =
            WorkbookAuthority::from_source(workbook.model(), Some(101), &[], None).unwrap();
        workbook.authority = AuthoritySlot::built(replacement);
        assert_stale(&mut workbook, &checkpoint);
    }
}
