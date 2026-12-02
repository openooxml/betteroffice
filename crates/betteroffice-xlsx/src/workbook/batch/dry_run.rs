//! A dry run of an edit batch: what applying it would produce, on a staged copy.

use std::collections::BTreeSet;

use ooxml_edit::{DryRunOptions, StepOutcome, TextChange};
use serde::{Deserialize, Serialize};
use xlsx_model::{CellRef, CellValue, ErrorValue, SheetId};
use xlsx_render::display_text;

use super::{
    EditCalculation, EditRefusal, EditRequest, Plan, Workbook, edit_calculation, edit_seeds,
};
use crate::Result;
use crate::workbook::target::{CellTarget, RangeTarget, cell_target};

/// A formula cell whose result becomes an error it did not have.
#[derive(Clone, Debug, Deserialize, Eq, PartialEq, Serialize)]
#[serde(rename_all = "camelCase")]
pub struct NewError {
    pub cell: CellTarget,
    pub error: ErrorValue,
}

/// What recalculating would do: [`EditCalculation`], plus the cells that turn into errors.
#[derive(Clone, Debug, Default, Deserialize, Eq, PartialEq, Serialize)]
#[serde(rename_all = "camelCase")]
pub struct DryCalculation {
    #[serde(flatten)]
    pub changes: EditCalculation,
    /// Cells written or recalculated into an error they did not hold, `#REF!`, `#DIV/0!`,
    /// `#VALUE!` and `#NAME?` among them.
    pub new_errors: Vec<NewError>,
    /// Whether `new_errors` stopped at the diagnostics cap.
    pub new_errors_truncated: bool,
}

/// What an XLSX batch would produce: text per cell, areas as ranges, and the calculation.
pub type DryRun = ooxml_edit::DryRun<CellTarget, RangeTarget, DryCalculation>;
pub type DryRunOutcome = std::result::Result<DryRun, EditRefusal>;

impl Workbook {
    /// Stages and recalculates a batch like [`Workbook::apply_edits`], then discards it. The
    /// version, history, proposals and collaborators are untouched. `Err` is an internal failure.
    ///
    /// `save_report` is not produced: XLSX has no save report to predict.
    pub fn dry_run(&self, request: &EditRequest, options: &DryRunOptions) -> Result<DryRunOutcome> {
        let Plan {
            base_version,
            keys,
            steps,
            changed,
            mut staged,
            ..
        } = match self.plan(request, false)? {
            Ok(plan) => plan,
            Err(refusal) => return Ok(Err(refusal)),
        };
        let seeds = edit_seeds(&steps, &changed);
        let recalculated = staged.as_mut().map(|prepared| {
            self.recalculate_edit_preview(prepared, &seeds, request.calculation.now_serial)
                .1
        });
        let after = staged.as_ref().map(|prepared| &prepared.model);
        let cap = options.change_cap();
        let outcomes = steps
            .iter()
            .zip(&changed)
            .map(|(planned, cells)| {
                let changes = match after {
                    Some(model) if options.text => cells
                        .iter()
                        .map(|cell| TextChange {
                            anchor: cell_target(&keys, planned.resolved.sheet, *cell),
                            before: text_at(&self.model, planned.resolved.sheet, *cell),
                            after: text_at(model, planned.resolved.sheet, *cell),
                        })
                        .collect(),
                    _ => Vec::new(),
                };
                let matches = planned
                    .replace
                    .as_ref()
                    .map_or(cells.len() as u32, |stats| stats.matched);
                StepOutcome::capped(planned.index, matches, changes, cap)
            })
            .collect();
        let affected = steps
            .iter()
            .zip(&changed)
            .filter(|(_, cells)| !cells.is_empty())
            .map(|(planned, _)| planned.target.clone())
            .collect();
        let calculation = match (&recalculated, after) {
            (Some(recalculated), Some(model)) if options.calculation => {
                let touched = recalculated
                    .changed
                    .iter()
                    .chain(&seeds)
                    .map(|(sheet, cell)| (sheet.0, cell.row, cell.col))
                    .collect::<BTreeSet<_>>();
                let new_errors = touched
                    .into_iter()
                    .filter(|(sheet, ..)| (*sheet as usize) < keys.len())
                    .filter_map(|(sheet, row, col)| {
                        let (sheet, cell) = (SheetId(sheet), CellRef::new(row, col));
                        let error = error_at(model, sheet, cell)?;
                        (Some(error) != error_at(&self.model, sheet, cell)).then(|| NewError {
                            cell: cell_target(&keys, sheet, cell),
                            error,
                        })
                    })
                    .collect::<Vec<_>>();
                let truncated = new_errors.len() > super::MAX_DIAGNOSTIC_CELLS;
                Some(DryCalculation {
                    changes: edit_calculation(&keys, recalculated, &seeds),
                    new_errors: new_errors
                        .into_iter()
                        .take(super::MAX_DIAGNOSTIC_CELLS)
                        .collect(),
                    new_errors_truncated: truncated,
                })
            }
            (None, _) if options.calculation => Some(DryCalculation::default()),
            _ => None,
        };
        Ok(Ok(DryRun {
            base_version,
            would_apply: staged.is_some(),
            steps: outcomes,
            affected,
            calculation,
            save_report: None,
        }))
    }
}

fn text_at(model: &xlsx_model::Workbook, sheet: SheetId, cell: CellRef) -> String {
    model
        .sheet(sheet)
        .and_then(|sheet| sheet.cell(cell))
        .map_or_else(String::new, |stored| {
            display_text(&model.styles, model.date_system, stored)
        })
}

fn error_at(model: &xlsx_model::Workbook, sheet: SheetId, cell: CellRef) -> Option<ErrorValue> {
    match model.sheet(sheet)?.cell(cell)?.value {
        CellValue::Error { value } => Some(value),
        _ => None,
    }
}
