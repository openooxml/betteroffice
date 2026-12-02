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

#[cfg(test)]
mod tests {
    use ooxml_edit::CheckpointError;

    use crate::{DeckSession, EditCtx, EditError};

    fn session() -> DeckSession {
        let mut package = pptx_parse::PptxPackage::default();
        package.presentation.width_emu = 9144000;
        package.presentation.height_emu = 6858000;
        DeckSession::from_package_with_fingerprint(package, "checkpoints".to_owned(), 7).unwrap()
    }

    fn add_slide(session: &DeckSession) {
        session
            .insert_slide(&EditCtx::local("test"), 0, None)
            .unwrap();
        session.add_undo_barrier();
    }

    fn assert_stale(session: &DeckSession, checkpoint: &ooxml_edit::Checkpoint) {
        assert!(matches!(
            session.restore_checkpoint(checkpoint),
            Err(EditError::Checkpoint(CheckpointError::Stale { .. }))
        ));
    }

    #[test]
    fn cleared_history_makes_an_empty_checkpoint_stale() {
        let session = session();
        let checkpoint = session.checkpoint("empty").unwrap();
        add_slide(&session);
        session.clear_undo_history();
        add_slide(&session);
        assert_stale(&session, &checkpoint);
        assert_eq!(session.slide_ids().unwrap().len(), 2);
    }

    #[test]
    fn a_replaced_branch_makes_a_checkpoint_stale() {
        let session = session();
        add_slide(&session);
        add_slide(&session);
        let checkpoint = session.checkpoint("two").unwrap();
        assert!(session.undo());
        add_slide(&session);
        assert_stale(&session, &checkpoint);
    }
}
