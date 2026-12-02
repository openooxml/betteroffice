use std::collections::BTreeSet;

use ooxml_edit::{Checkpoint, CheckpointError, RestoreOutcome};

use crate::{DeckSession, EditResult};

impl DeckSession {
    /// Marks the current local history position under `name`.
    pub fn checkpoint(&self, name: &str) -> EditResult<Checkpoint> {
        let checkpoint = Checkpoint::mint(name, self.version());
        let mark = self.undo.borrow_mut().mark();
        self.watch_peers(checkpoint.id())?;
        self.checkpoints.borrow_mut().insert(checkpoint.id(), mark);
        Ok(checkpoint)
    }

    /// Undoes this session's own changes since `checkpoint` as one redoable history step.
    pub fn restore_checkpoint(&self, checkpoint: &Checkpoint) -> EditResult<RestoreOutcome> {
        let steps = {
            let marks = self.checkpoints.borrow();
            let mark = marks
                .get(&checkpoint.id())
                .ok_or_else(|| CheckpointError::Unknown {
                    name: checkpoint.name().to_owned(),
                })?;
            self.undo
                .borrow()
                .steps_since(mark)
                .ok_or_else(|| CheckpointError::Stale {
                    name: checkpoint.name().to_owned(),
                })?
        };
        let mut slides = BTreeSet::new();
        let (mut order, mut deck_size, mut applied) = (false, false, 0);
        for _ in 0..steps {
            let receipt = self.history_step_unfiltered(false)?;
            if !receipt.applied {
                break;
            }
            applied += 1;
            slides.extend(receipt.changed_slide_ids);
            order |= receipt.slide_order_changed;
            deck_size |= receipt.deck_size_changed;
        }
        let mut undo = self.undo.borrow_mut();
        undo.merge_redo(&self.doc, applied)?;
        undo.add_undo_barrier();
        drop(undo);
        let overlapped = self.peer_touch(checkpoint.id()).is_some_and(|touch| {
            slides.extend(touch.own.slides);
            order |= touch.own.order;
            deck_size |= touch.own.deck_size;
            (order && touch.peer.order)
                || (deck_size && touch.peer.deck_size)
                || touch.peer.slides.intersection(&slides).next().is_some()
        });
        Ok(RestoreOutcome {
            version: self.version(),
            steps: applied,
            overlapped,
            redo: None,
        })
    }

    pub fn discard_checkpoint(&self, checkpoint: &Checkpoint) {
        self.checkpoints.borrow_mut().remove(&checkpoint.id());
        self.unwatch_peers(checkpoint.id());
    }
}
