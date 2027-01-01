//! A pending proposal's outcome, computed on a copy of the model.

#[cfg(feature = "raster")]
use std::borrow::Cow;
use std::collections::HashSet;
#[cfg(feature = "raster")]
use std::sync::Arc;

#[cfg(feature = "raster")]
use ooxml_drawingml::chart::ChartSpace;
#[cfg(feature = "raster")]
use xlsx_model::{SheetChart, SheetPicture};
#[cfg(feature = "raster")]
use xlsx_parse::ChartRefreshPlan;
#[cfg(feature = "raster")]
use xlsx_render::{
    GridGeometry, RenderError, build_display_list_with_geometry_and_formats, scaled,
};

use xlsx_calc::RecalcResult;
use xlsx_ops::Proposal;
use xlsx_parse::DefinedFunctionNames;

use super::proposals::proposal_targets;
use super::{
    CellRef, CellValue, SheetId, Workbook, WorkbookModel, models_semantically_equal,
    recalculate_committed_cell_inputs, shown_input, with_shared_model,
};
#[cfg(feature = "raster")]
use super::{png_viewport, validate_range};
use crate::Error;
#[cfg(feature = "raster")]
use crate::conditional::Budget;
use crate::{
    CalculationOptions, CellAddress, ProposalPreview, ProposedCellChange, RecalculatedCell, Result,
};
#[cfg(feature = "raster")]
use crate::{RenderOptions, RenderedPng};

impl Workbook {
    /// What accepting proposal `id` would change. The workbook and the proposal stay as they are.
    pub fn preview_proposal(
        &self,
        id: &str,
        options: CalculationOptions,
    ) -> Result<ProposalPreview> {
        let Outcome {
            proposal,
            model: after,
            recalc,
            ..
        } = self.proposal_outcome(id, options)?;
        let edited = || {
            let edits = proposal.edits.iter();
            edits.map(|edit| (SheetId(edit.sheet), CellRef::new(edit.row, edit.col)))
        };
        let mut cells = written_cells(&self.model, &after, edited());
        for (cell, edit) in cells.iter_mut().zip(&proposal.edits) {
            cell.a1.clone_from(&edit.a1);
        }
        let recalculated = recalculated_cells(&self.model, &after, recalc, &edited().collect());
        Ok(ProposalPreview {
            proposal,
            cells,
            recalculated,
        })
    }

    /// [`Self::render_sheet`] of `sheet` as accepting proposal `id` would leave it, changing nothing.
    #[cfg(feature = "raster")]
    pub fn render_proposal(
        &self,
        id: &str,
        sheet: SheetId,
        options: &RenderOptions,
        calculation: CalculationOptions,
    ) -> Result<RenderedPng> {
        if !(options.scale.is_finite() && options.scale > 0.0) {
            return Err(Error::InvalidScale(options.scale));
        }
        if let Some(range) = options.range {
            validate_range(range)?;
        }
        self.render_planned_proposal(id, sheet, calculation, |_| Ok(options.clone()))
    }

    /// [`Self::render_proposal`] with the options that `plan` picks from the geometry the sheet
    /// then has.
    ///
    /// For betteroffice-agents, no promise.
    #[cfg(feature = "raster")]
    #[doc(hidden)]
    pub fn render_planned_proposal<E: From<Error>>(
        &self,
        id: &str,
        sheet: SheetId,
        calculation: CalculationOptions,
        plan: impl FnOnce(&GridGeometry) -> std::result::Result<RenderOptions, E>,
    ) -> std::result::Result<RenderedPng, E> {
        let outcome = self.proposal_outcome(id, calculation)?;
        let sheet_ref = outcome.model.sheet(sheet);
        let sheet_ref = sheet_ref.ok_or(Error::SheetOutOfRange(sheet))?;
        let geometry = GridGeometry::new(sheet_ref, &outcome.model.styles);
        let options = plan(&geometry)?;
        if let Some(range) = options.range {
            validate_range(range)?;
        }
        self.paint_outcome(outcome, sheet, &geometry, &options, calculation)
            .map_err(E::from)
    }

    #[cfg(feature = "raster")]
    fn paint_outcome(
        &self,
        outcome: Outcome,
        sheet: SheetId,
        geometry: &GridGeometry,
        options: &RenderOptions,
        calculation: CalculationOptions,
    ) -> Result<RenderedPng> {
        let Outcome {
            model: after,
            written,
            recalc,
            ..
        } = outcome;
        let sheet_ref = after.sheet(sheet).ok_or(Error::SheetOutOfRange(sheet))?;
        let pictures = self.sheet_pictures(sheet);
        let (viewport, width, height) = png_viewport(sheet_ref, geometry, options, &pictures)?;
        let runs = |at: CellRef| {
            if written.contains(&(sheet, at)) {
                None
            } else {
                self.painted_text_runs(sheet, at)
            }
        };
        let (now_serial, limited): (_, Cow<'_, [CellAddress]>) = match recalc {
            Some(recalc) => (
                calculation.now_serial,
                Cow::Owned(
                    recalc
                        .limited_cells
                        .into_iter()
                        .map(|(sheet, cell)| CellAddress { sheet, cell })
                        .collect(),
                ),
            ),
            None => (
                self.calculated_now,
                Cow::Borrowed(self.last_calculation.limited_cells.as_slice()),
            ),
        };
        let owner = sheet_ref.name.clone();
        // a cell the proposal writes holds no picture any more, whatever its new value
        let mut pictures = self.sheet_pictures(sheet);
        let ended = |picture: &SheetPicture| {
            xlsx_render::picture_cell(picture).is_some_and(|at| written.contains(&(sheet, at)))
        };
        if pictures.iter().any(ended) {
            Arc::make_mut(&mut pictures).retain(|picture| !ended(picture));
        }
        let display_list = build_display_list_with_geometry_and_formats(
            &after,
            sheet,
            &viewport,
            &[],
            geometry,
            None,
            &pictures,
            self.text_runs_lookup(&runs),
            |chart| self.outcome_chart_space(&after, &owner, chart),
            |rows, cols| {
                let (mut formats, _) = crate::conditional::Cache::default().effects(
                    (0, now_serial),
                    &limited,
                    &self.preserved.axes,
                    &after,
                    sheet,
                    rows,
                    cols,
                    Budget::Complete,
                );
                self.keep_fonts_under_runs(&mut formats, &runs);
                formats
            },
        )?;
        let display_list = if options.scale == 1.0 {
            display_list
        } else {
            scaled(display_list, options.scale)
        };
        self.rasterize_display_list(&display_list, width, height, None, options.fonts)
    }

    /// A chart of `owner` resolved against `model`, bypassing the chart cache.
    #[cfg(feature = "raster")]
    fn outcome_chart_space(
        &self,
        model: &WorkbookModel,
        owner: &str,
        chart: &SheetChart,
    ) -> std::result::Result<Arc<ChartSpace>, RenderError> {
        let failed = || RenderError::ChartParseFailed {
            part: chart.part.clone(),
        };
        if chart.raw_xml.is_some() {
            let bytes = self
                .chart_bytes(chart, model, owner)
                .map_err(|_| failed())?;
            return xlsx_parse::edited_chart_space(&bytes, model, owner, &model.styles.theme)
                .map(Arc::new)
                .ok_or_else(failed);
        }
        let bytes = self.chart_part(chart)?;
        let cached = self
            .chart_cache
            .lock()
            .unwrap_or_else(|e| e.into_inner())
            .plans
            .get(&chart.part)
            .cloned();
        let plan = cached.unwrap_or_else(|| Arc::new(ChartRefreshPlan::new(bytes)));
        if plan.references_moved(&chart.refs)
            && let Ok(bytes) = self.chart_bytes(chart, model, owner)
        {
            let moved = ChartRefreshPlan::new(&bytes);
            let refresh = moved.refresh_with_file(&plan, model, owner, || self.chart_file());
            return moved
                .chart_space(&refresh, &bytes, &model.styles.theme)
                .map(Arc::new)
                .ok_or_else(failed);
        }
        let refresh = plan.refresh_with_file(&plan, model, owner, || self.chart_file());
        plan.chart_space(&refresh, bytes, &model.styles.theme)
            .map(Arc::new)
            .ok_or_else(failed)
    }

    /// What accepting proposal `id` without force leaves, by the rules `accept_proposal` follows.
    fn proposal_outcome(&self, id: &str, options: CalculationOptions) -> Result<Outcome> {
        let proposal = self.pending_proposal(id)?;
        let unchanged = |proposal| Outcome {
            proposal,
            model: self.model.clone(),
            written: HashSet::new(),
            recalc: None,
        };
        if proposal.edits.is_empty() {
            return Ok(unchanged(proposal));
        }
        self.refuse_stale_proposal(&proposal, false)?;
        let mut before = self.model.clone();
        if self.is_collaborative() {
            before = with_shared_model(&mut before, WorkbookModel::clone);
        }
        let mut after = before.clone();
        let staged = self.stage_proposal(&proposal, &mut after, options)?;
        if staged.ops.is_empty() || models_semantically_equal(&after, &before) {
            return Ok(unchanged(proposal));
        }
        if let Some(refreshed) = self.moved_results(&proposal, &after, options)? {
            return Err(Error::StaleProposal(proposal_targets(&refreshed)));
        }
        let mut prepared = self.prepare_proposal_commit(after, staged.ops, staged.inverses)?;
        let alternate = self.cell_alternate_preview_hint(
            staged.touched.iter().map(|(sheet, ..)| *sheet),
            prepared.model.styles != self.model.styles,
        )?;
        let mut graph = (self.graph.is_some() || alternate != Some(true))
            .then(|| self.copy_cell_graph(self.graph.as_ref()));
        let previous = self.graph.as_ref().or(graph.as_ref());
        let precalculate = alternate.unwrap_or_else(|| {
            self.has_alternate_formula_cells(previous.expect("graph initialized"))
        });
        let tables_changed =
            prepared.table_references_rewritten() || self.model.tables != prepared.model.tables;
        let seeds: Vec<_> = staged
            .touched
            .iter()
            .map(|(sheet, cell, _)| (*sheet, *cell))
            .collect();
        let precalculated = precalculate.then(|| {
            self.recalculate_prepared_cells(
                &mut prepared,
                &staged.touched,
                &seeds,
                tables_changed,
                options,
                graph.as_ref(),
            )
            .1
        });
        self.validate_prepared_alternate_preview(&prepared.model, &prepared.ops)?;
        let recalc = precalculated.unwrap_or_else(|| {
            recalculate_committed_cell_inputs(
                &mut prepared.model,
                &mut graph,
                &staged.touched,
                &seeds,
                tables_changed,
                options,
                self.rand_seed,
            )
        });
        Ok(Outcome {
            proposal,
            model: prepared.model,
            written: seeds.into_iter().collect(),
            recalc: Some(recalc),
        })
    }
}

/// What `cells` hold before and after.
pub(super) fn written_cells(
    before: &WorkbookModel,
    after: &WorkbookModel,
    cells: impl Iterator<Item = (SheetId, CellRef)>,
) -> Vec<ProposedCellChange> {
    let before_names = DefinedFunctionNames::for_locale(&before.defined_names, None);
    let after_names = DefinedFunctionNames::for_locale(&after.defined_names, None);
    cells
        .map(|(sheet, cell)| {
            let visible = Some(sheet);
            ProposedCellChange {
                address: CellAddress { sheet, cell },
                a1: cell.to_a1(),
                input_before: shown_input(before, sheet, cell, before_names.visible_from(visible))
                    .0,
                input_after: shown_input(after, sheet, cell, after_names.visible_from(visible)).0,
                value_before: value_at(before, sheet, cell),
                value_after: value_at(after, sheet, cell),
            }
        })
        .collect()
}

/// The cells outside `written` whose value the recalculation moved, in sheet and row order.
pub(super) fn recalculated_cells(
    before: &WorkbookModel,
    after: &WorkbookModel,
    recalc: Option<RecalcResult>,
    written: &HashSet<(SheetId, CellRef)>,
) -> Vec<RecalculatedCell> {
    let mut recalculated: Vec<_> = recalc
        .map(|recalc| recalc.changed)
        .unwrap_or_default()
        .into_iter()
        .filter(|at| !written.contains(at))
        .filter_map(|(sheet, cell)| {
            let value_before = value_at(before, sheet, cell);
            let value_after = value_at(after, sheet, cell);
            (value_before != value_after).then(|| RecalculatedCell {
                address: CellAddress { sheet, cell },
                a1: cell.to_a1(),
                value_before,
                value_after,
            })
        })
        .collect();
    recalculated.sort_by_key(|changed| {
        let at = changed.address;
        (at.sheet.0, at.cell.row, at.cell.col)
    });
    recalculated
}

/// A proposal and the model accepting it leaves: the cells it writes and their recalculation,
/// with no recalculation for a proposal that changes nothing.
struct Outcome {
    proposal: Proposal,
    model: WorkbookModel,
    #[cfg_attr(not(feature = "raster"), expect(dead_code))]
    written: HashSet<(SheetId, CellRef)>,
    recalc: Option<RecalcResult>,
}

fn value_at(model: &WorkbookModel, sheet: SheetId, cell: CellRef) -> CellValue {
    model
        .sheet(sheet)
        .and_then(|sheet| sheet.cell(cell))
        .map(|cell| cell.value.clone())
        .unwrap_or_default()
}
