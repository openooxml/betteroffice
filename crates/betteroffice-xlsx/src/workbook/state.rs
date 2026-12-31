use xlsx_parse::DefinedFunctionNames;

use super::*;
use crate::{CellAddress, ProposedCellChange, RecalculatedCell};

/// A workbook as it was, with its proposals and undo history.
///
/// For betteroffice-agents, no promise.
#[doc(hidden)]
#[derive(Clone)]
pub struct WorkbookState {
    recovery: Arc<Vec<u8>>,
    invalidated_text_sources: Option<BTreeSet<(usize, u32, u32)>>,
    last_calculation: CalculationResult,
    calculated_now: Option<f64>,
}

type SheetsSince = (
    Vec<Option<usize>>,
    Vec<ProposedCellChange>,
    Vec<RecalculatedCell>,
);

impl Workbook {
    /// Refuses a collaborative workbook.
    ///
    /// For betteroffice-agents, no promise.
    #[doc(hidden)]
    pub fn state(&self) -> Result<WorkbookState> {
        Ok(WorkbookState {
            recovery: Arc::new(self.recovery_checkpoint_with_history(0, None, true)?),
            invalidated_text_sources: self.invalidated_text_sources.clone(),
            last_calculation: self.last_calculation.clone(),
            calculated_now: self.calculated_now,
        })
    }

    /// Puts `state` in place of the current one under a new version. Fonts and observers stay,
    /// and proposal ids given out since are not given out again.
    ///
    /// For betteroffice-agents, no promise.
    #[doc(hidden)]
    pub fn replace_state(&mut self, state: &WorkbookState) -> Result<()> {
        let (mut next, ..) =
            Self::restore_recovery(&state.recovery, Some(&state.last_calculation))?;
        next.invalidated_text_sources = state.invalidated_text_sources.clone();
        next.calculated_now = state.calculated_now;
        next.version_nonce = batch::mint_nonce();
        let used = self.proposals.id_counter();
        if used > next.proposals.id_counter() {
            let mut proposals = ProposalSet::with_id_counter(used);
            for proposal in next.proposals.list() {
                proposals.add(proposal.clone());
            }
            next.proposals = proposals;
        }
        #[cfg(feature = "fonts")]
        std::mem::swap(&mut next.font_manager, &mut self.font_manager);
        #[cfg(all(feature = "fonts", feature = "raster"))]
        std::mem::swap(&mut next.fonts, &mut self.fonts);
        std::mem::swap(&mut next.update_observers, &mut self.update_observers);
        *self = next;
        Ok(())
    }

    /// Where each sheet stood at `state`, the cells with another input than there, and those where
    /// the same formula gives another value, both at their address now. A sheet keeps its place in
    /// the source file, one without is known by its name. Cells of sheets that `state` alone has
    /// are left out.
    ///
    /// For betteroffice-agents, no promise.
    #[doc(hidden)]
    pub fn cells_changed_since(&self, state: &WorkbookState) -> Result<SheetsSince> {
        let (earlier, ..) = Self::restore_recovery(&state.recovery, Some(&state.last_calculation))?;
        let places = self.places_in(&earlier);
        let old_names = DefinedFunctionNames::for_locale(&earlier.model.defined_names, None);
        let new_names = DefinedFunctionNames::for_locale(&self.model.defined_names, None);
        let blank = Sheet::default();
        let (mut written, mut recalculated) = (Vec::new(), Vec::new());
        for (index, (&place, new)) in places.iter().zip(&self.model.sheets).enumerate() {
            let sheet = SheetId(index as u32);
            let old_sheet = place.map(|place| SheetId(place as u32));
            let old = place.map_or(&blank, |place| &earlier.model.sheets[place]);
            let mut cells: Vec<_> = new.iter_cells().map(|(cell, _)| cell).collect();
            let gone = old.iter_cells().map(|(cell, _)| cell);
            cells.extend(gone.filter(|&cell| new.cell(cell).is_none()));
            let (old_spills, new_spills) = (spilled(old), spilled(new));
            cells.retain(|&cell| {
                content(old, cell) != content(new, cell)
                    || old_spills.contains(&cell) != new_spills.contains(&cell)
            });
            cells.sort_by_key(|cell| (cell.row, cell.col));
            for cell in cells {
                let before = match old_sheet {
                    Some(sheet) if !old_spills.contains(&cell) => {
                        let names = old_names.visible_from(Some(sheet));
                        shown_input(&earlier.model, sheet, cell, names)
                    }
                    _ => Default::default(),
                };
                let spills = new_spills.contains(&cell);
                let after = match spills {
                    true => Default::default(),
                    false => {
                        let names = new_names.visible_from(Some(sheet));
                        shown_input(&self.model, sheet, cell, names)
                    }
                };
                let (address, a1) = (CellAddress { sheet, cell }, cell.to_a1());
                let value = |sheet| content(sheet, cell).1.cloned().unwrap_or_default();
                let (value_before, value_after) = (value(old), value(new));
                if before == after && (after.1 || spills || old_spills.contains(&cell)) {
                    if value_before == value_after {
                        continue;
                    }
                    recalculated.push(RecalculatedCell {
                        address,
                        a1,
                        value_before,
                        value_after,
                    });
                } else {
                    written.push(ProposedCellChange {
                        address,
                        a1,
                        input_before: before.0,
                        input_after: after.0,
                        value_before,
                        value_after,
                    });
                }
            }
        }
        Ok((places, written, recalculated))
    }

    fn places_in(&self, earlier: &Workbook) -> Vec<Option<usize>> {
        fn known(book: &Workbook) -> impl Iterator<Item = (Option<usize>, Option<&str>)> {
            let sheets = book.preserved.origins.iter().zip(&book.model.sheets);
            sheets.map(|(origin, sheet)| (*origin, origin.is_none().then_some(&*sheet.name)))
        }
        let places: HashMap<_, _> = known(earlier).zip(0..).collect();
        known(self)
            .map(|sheet| places.get(&sheet).copied())
            .collect()
    }
}

/// The formula and value of a cell; a blank one that has a format is as good as none.
fn content(sheet: &Sheet, cell: CellRef) -> (Option<&str>, Option<&CellValue>) {
    let stored = sheet.cell(cell);
    let value = stored.map(|cell| &cell.value);
    (
        stored.and_then(|cell| cell.formula.as_deref()),
        value.filter(|value| **value != CellValue::Empty),
    )
}

/// The cells that hold a part of an array formula's result and no formula of their own.
pub(super) fn spilled(sheet: &Sheet) -> HashSet<CellRef> {
    let areas = sheet
        .array_formulas()
        .filter(|&(anchor, _)| sheet.cell(anchor).is_some_and(owns_formula));
    let cells = areas.flat_map(|(_, area)| sheet.cells_in_range(area));
    let filled = cells.filter(|(_, cell)| !owns_formula(cell));
    filled.map(|(at, _)| at).collect()
}

fn owns_formula(cell: &xlsx_model::Cell) -> bool {
    let formula = cell.formula.as_deref();
    formula.is_some_and(|formula| !formula.trim().is_empty())
}
