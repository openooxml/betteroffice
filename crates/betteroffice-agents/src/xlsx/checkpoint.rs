use std::sync::PoisonError;

use betteroffice_xlsx::WorkbookState;
use serde::{Deserialize, Serialize};

use super::{RecalculatedCell, WrittenCell, XlsxAgentWorkbook, attribution, proposals};
use crate::checkpoint::refuse_shared;
use crate::order::moved;
use crate::{Checkpoint, Restored, Result};

/// A sheet that was added, deleted, renamed or moved.
#[derive(Clone, Debug, PartialEq, Eq, Serialize, Deserialize)]
#[serde(rename_all = "camelCase")]
pub struct SheetChange {
    /// None for a sheet that was added.
    pub name_before: Option<String>,
    /// None for a sheet that was deleted.
    pub name_after: Option<String>,
    pub moved: bool,
}

/// What is different now from a checkpoint. Cells are listed where they are now; formats, charts
/// and the cells of deleted sheets are not. A sheet that is not in the file yet counts as another
/// one once it is renamed.
/// Defined names, tables, merges and filters are also omitted.
#[derive(Clone, Debug, PartialEq, Serialize, Deserialize)]
#[serde(rename_all = "camelCase")]
pub struct Changes {
    /// The version at the checkpoint.
    pub since: String,
    pub version: String,
    pub sheets: Vec<SheetChange>,
    pub changes: Vec<WrittenCell>,
    pub recalculated: Vec<RecalculatedCell>,
}

pub(super) struct State {
    /// The name and id of each sheet.
    sheets: Vec<(String, String)>,
    notes: Vec<attribution::Note>,
    proposals: proposals::Store,
    workbook: WorkbookState,
}

impl XlsxAgentWorkbook {
    /// Keeps the workbook as it is now, with its proposals and undo history, for
    /// [`Self::restore`]. It holds a copy of the file.
    pub fn checkpoint(&mut self) -> Result<Checkpoint> {
        refuse_shared(self.workbook.is_collaborative())?;
        self.checkpoints.room()?;
        let (version, state) = (self.workbook.version(), self.state()?);
        Ok(self.checkpoints.add(version.to_string(), state))
    }

    /// Puts the workbook back as it was at a checkpoint, which stays. A formula with a function
    /// that is not known, and what is calculated from it, can keep the value it shows, as in a file
    /// that was just opened.
    /// Update observers receive no notification.
    pub fn restore(&mut self, id: &str) -> Result<Restored> {
        refuse_shared(self.workbook.is_collaborative())?;
        let (_, earlier) = self.checkpoints.get(id)?;
        let (version, left) = (self.workbook.version(), self.state()?);
        self.workbook.replace_state(&earlier.workbook)?;
        self.proposals.revert(&earlier.proposals);
        self.notes.clone_from(&earlier.notes);
        self.comments = Default::default();
        let catalog = self.catalog.get_mut();
        catalog.unwrap_or_else(PoisonError::into_inner).entries = earlier.sheets.clone();
        Ok(Restored {
            version: self.workbook.version().to_string(),
            undo: self.checkpoints.leave(version.to_string(), left),
        })
    }

    pub fn discard_checkpoint(&mut self, id: &str) -> Result<()> {
        self.checkpoints.discard(id)
    }

    pub fn changes_since(&self, id: &str) -> Result<Changes> {
        let (checkpoint, earlier) = self.checkpoints.get(id)?;
        let (places, cells, recalculated) = self.workbook.cells_changed_since(&earlier.workbook)?;
        let catalog = self.catalog();
        let changes = cells
            .into_iter()
            .map(|cell| WrittenCell::new(&catalog, cell));
        let recalculated = recalculated.into_iter();
        let recalculated = recalculated.map(|cell| RecalculatedCell::new(&catalog, cell));
        let changes = Changes {
            since: checkpoint.version.clone(),
            version: self.workbook.version().to_string(),
            sheets: sheet_changes(&earlier.sheets, &places, &catalog.entries),
            changes: changes.collect::<Result<_>>()?,
            recalculated: recalculated.collect::<Result<_>>()?,
        };
        Ok(changes)
    }

    fn state(&self) -> Result<State> {
        Ok(State {
            sheets: self.catalog().entries.clone(),
            notes: self.notes.clone(),
            proposals: self.proposals.clone(),
            workbook: self.workbook.state()?,
        })
    }
}

/// `places` tells where each of `sheets` stood in `earlier`.
fn sheet_changes(
    earlier: &[(String, String)],
    places: &[Option<usize>],
    sheets: &[(String, String)],
) -> Vec<SheetChange> {
    let moved = moved(0..earlier.len(), places.iter().flatten().copied());
    let mut kept = vec![false; earlier.len()];
    let mut changes = Vec::new();
    for (place, (name, _)) in places.iter().zip(sheets) {
        let before = place.map(|place| {
            kept[place] = true;
            &earlier[place].0
        });
        let moved = place.is_some_and(|place| moved.contains(&place));
        if before != Some(name) || moved {
            changes.push(SheetChange {
                name_before: before.cloned(),
                name_after: Some(name.clone()),
                moved,
            });
        }
    }
    for (place, (name, _)) in earlier.iter().enumerate() {
        if !kept[place] {
            changes.push(SheetChange {
                name_before: Some(name.clone()),
                name_after: None,
                moved: false,
            });
        }
    }
    changes
}
