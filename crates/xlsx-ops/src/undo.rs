//! undo/redo over committed transactions. each stack entry is the base-op list
//! that reverses one transaction; undoing replays it and captures a redo inverse.

use serde::{Deserialize, Serialize};
use xlsx_model::Workbook;

use crate::apply::{OpError, apply_history_ops, apply_ops};
use crate::op::{Op, Transaction};

#[derive(Debug, Clone, Default, Serialize, Deserialize)]
#[serde(deny_unknown_fields)]
pub struct UndoStack {
    undo: Vec<Vec<Op>>,
    redo: Vec<Vec<Op>>,
    #[serde(skip)]
    undo_ids: Vec<u64>,
    #[serde(skip)]
    redo_ids: Vec<u64>,
    #[serde(skip)]
    next_id: u64,
    #[serde(skip)]
    epoch: u64,
}

impl UndoStack {
    pub fn new() -> Self {
        Self::default()
    }

    #[doc(hidden)]
    pub fn recovery_stacks(&self) -> (&[Vec<Op>], &[Vec<Op>]) {
        (&self.undo, &self.redo)
    }

    #[doc(hidden)]
    pub fn from_recovery_stacks(undo: Vec<Vec<Op>>, redo: Vec<Vec<Op>>) -> Self {
        let undo_ids = (0..undo.len() as u64).collect();
        let redo_ids = (undo.len() as u64..(undo.len() + redo.len()) as u64).collect();
        Self {
            next_id: (undo.len() + redo.len()) as u64,
            undo,
            redo,
            undo_ids,
            redo_ids,
            epoch: 0,
        }
    }

    fn mint(&mut self) -> u64 {
        self.next_id += 1;
        self.next_id
    }

    /// The identity of the undo entry at `index`, unique for the life of the stack.
    pub fn undo_entry_id(&self, index: usize) -> Option<u64> {
        self.undo_ids.get(index).copied()
    }

    /// Counts the times history was cleared.
    pub fn epoch(&self) -> u64 {
        self.epoch
    }

    pub fn can_undo(&self) -> bool {
        !self.undo.is_empty()
    }

    pub fn can_redo(&self) -> bool {
        !self.redo.is_empty()
    }

    pub fn undo_depth(&self) -> usize {
        self.undo.len()
    }

    pub fn redo_depth(&self) -> usize {
        self.redo.len()
    }

    pub fn clear(&mut self) {
        self.undo.clear();
        self.redo.clear();
        self.undo_ids.clear();
        self.redo_ids.clear();
        self.epoch += 1;
    }

    /// apply a transaction's ops and record its inverse for undo; clears the
    /// redo stack.
    pub fn commit(&mut self, wb: &mut Workbook, tx: &Transaction) -> Result<(), OpError> {
        let inverse = apply_ops(wb, &tx.ops)?;
        self.record(inverse);
        Ok(())
    }

    /// record the inverse of a transaction the caller already applied to the
    /// workbook, skipping a second apply pass; clears the redo stack.
    pub fn record(&mut self, inverse: Vec<Op>) {
        if inverse.is_empty() {
            return;
        }
        let id = self.mint();
        self.undo.push(inverse);
        self.undo_ids.push(id);
        self.redo.clear();
        self.redo_ids.clear();
    }

    /// the ops the next `undo` would apply, so a caller that must clear a
    /// fallible gate before the workbook changes can check them first.
    pub fn next_undo(&self) -> Option<&[Op]> {
        self.undo.last().map(Vec::as_slice)
    }

    /// the ops the next `redo` would apply.
    pub fn next_redo(&self) -> Option<&[Op]> {
        self.redo.last().map(Vec::as_slice)
    }

    /// fold the newest `count` redo entries into one that replays them in redo order.
    pub fn merge_redo(&mut self, count: usize) {
        if count < 2 || count > self.redo.len() {
            return;
        }
        let tail = self.redo.split_off(self.redo.len() - count);
        self.redo_ids.truncate(self.redo.len());
        let id = self.mint();
        self.redo_ids.push(id);
        self.redo.push(tail.into_iter().rev().flatten().collect());
    }

    /// reverse the most recent transaction, returning the ops applied.
    pub fn undo(&mut self, wb: &mut Workbook) -> Result<Option<Vec<Op>>, OpError> {
        let Some(ops) = self.undo.last().cloned() else {
            return Ok(None);
        };
        let redo_inverse = apply_history_ops(wb, &ops)?;
        self.undo.pop();
        let id = self.undo_ids.pop().unwrap_or_else(|| self.mint());
        self.redo.push(redo_inverse);
        self.redo_ids.push(id);
        Ok(Some(ops))
    }

    /// re-apply the most recently undone transaction.
    pub fn redo(&mut self, wb: &mut Workbook) -> Result<Option<Vec<Op>>, OpError> {
        let Some(ops) = self.redo.last().cloned() else {
            return Ok(None);
        };
        let undo_inverse = apply_history_ops(wb, &ops)?;
        self.redo.pop();
        let id = self.redo_ids.pop().unwrap_or_else(|| self.mint());
        self.undo.push(undo_inverse);
        self.undo_ids.push(id);
        Ok(Some(ops))
    }
}

#[cfg(test)]
mod tests {
    use super::*;
    use crate::op::{CellState, Provenance};
    use xlsx_model::{Cell, CellProvider, CellRef, CellValue, Sheet, SheetId, Workbook};

    fn r(a1: &str) -> CellRef {
        CellRef::parse_a1(a1).unwrap()
    }

    fn set(a1: &str, v: f64) -> Op {
        Op::SetCell {
            sheet: SheetId(0),
            at: r(a1),
            cell: CellState {
                value: CellValue::Number { value: v },
                ..Default::default()
            },
        }
    }

    #[test]
    fn commit_undo_redo_cycle() {
        let mut wb = Workbook::default();
        wb.sheets.push(Sheet::new("Sheet1"));

        let tx = Transaction::new(vec![set("A1", 1.0), set("B1", 2.0)], Provenance::User);
        let mut stack = UndoStack::new();
        stack.commit(&mut wb, &tx).unwrap();
        assert_eq!(
            wb.value(SheetId(0), r("A1")),
            CellValue::Number { value: 1.0 }
        );
        assert_eq!(
            wb.value(SheetId(0), r("B1")),
            CellValue::Number { value: 2.0 }
        );

        assert!(stack.can_undo());
        stack.undo(&mut wb).unwrap();
        assert_eq!(wb.value(SheetId(0), r("A1")), CellValue::Empty);
        assert_eq!(wb.value(SheetId(0), r("B1")), CellValue::Empty);

        assert!(stack.can_redo());
        stack.redo(&mut wb).unwrap();
        assert_eq!(
            wb.value(SheetId(0), r("A1")),
            CellValue::Number { value: 1.0 }
        );
        assert_eq!(
            wb.value(SheetId(0), r("B1")),
            CellValue::Number { value: 2.0 }
        );
    }

    #[test]
    fn undo_preserves_prior_value_not_just_empty() {
        let mut wb = Workbook::default();
        wb.sheets.push(Sheet::new("Sheet1"));
        wb.sheet_mut(SheetId(0)).unwrap().set_cell(
            r("A1"),
            Cell {
                value: CellValue::Number { value: 5.0 },
                ..Default::default()
            },
        );

        let mut stack = UndoStack::new();
        stack
            .commit(
                &mut wb,
                &Transaction::new(vec![set("A1", 99.0)], Provenance::User),
            )
            .unwrap();
        assert_eq!(
            wb.value(SheetId(0), r("A1")),
            CellValue::Number { value: 99.0 }
        );
        stack.undo(&mut wb).unwrap();
        assert_eq!(
            wb.value(SheetId(0), r("A1")),
            CellValue::Number { value: 5.0 }
        );
    }

    #[test]
    fn empty_stacks_return_none() {
        let mut wb = Workbook::default();
        let mut stack = UndoStack::new();
        assert_eq!(stack.undo(&mut wb).unwrap(), None);
        assert_eq!(stack.redo(&mut wb).unwrap(), None);
    }

    #[test]
    fn failed_undo_keeps_history_and_workbook_state() {
        let mut wb = Workbook::default();
        wb.sheets.push(Sheet::new("Sheet1"));
        let before = wb.clone();
        let mut stack = UndoStack::new();
        stack.undo.push(vec![
            set("A1", 1.0),
            Op::SetCell {
                sheet: SheetId(9),
                at: r("A1"),
                cell: CellState::default(),
            },
        ]);
        assert!(stack.undo(&mut wb).is_err());
        assert!(stack.can_undo());
        assert_eq!(wb, before);
    }
}
