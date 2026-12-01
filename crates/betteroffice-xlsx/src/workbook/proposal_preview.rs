//! A pending proposal's outcome, computed on a copy of the model.

use std::collections::HashSet;
#[cfg(feature = "raster")]
use std::sync::Arc;

#[cfg(feature = "raster")]
use ooxml_drawingml::chart::ChartSpace;
#[cfg(feature = "raster")]
use xlsx_model::SheetChart;
#[cfg(feature = "raster")]
use xlsx_parse::ChartRefreshPlan;
#[cfg(feature = "raster")]
use xlsx_render::{
    GridGeometry, RenderError, build_display_list_with_geometry_and_formats, scaled,
};

use xlsx_calc::{RecalcResult, rebuild_and_recalc_all_with_seed};
use xlsx_ops::Proposal;
use xlsx_parse::DefinedFunctionNames;

use super::{CellRef, CellValue, SheetId, Workbook, WorkbookModel, shown_input};
#[cfg(feature = "raster")]
use super::{png_viewport, validate_range};
#[cfg(feature = "raster")]
use crate::conditional::Budget;
use crate::{
    CalculationOptions, CellAddress, ProposalPreview, ProposedCellChange, RecalculatedCell, Result,
};
#[cfg(feature = "raster")]
use crate::{Error, RenderOptions, RenderedPng};

impl Workbook {
    /// What accepting proposal `id` would change. The workbook and the proposal stay as they are.
    pub fn preview_proposal(
        &self,
        id: &str,
        options: CalculationOptions,
    ) -> Result<ProposalPreview> {
        let (proposal, after, recalc) = self.proposal_outcome(id, options)?;
        let before_names = DefinedFunctionNames::new(&self.model.defined_names);
        let after_names = DefinedFunctionNames::new(&after.defined_names);
        let edited: HashSet<_> = proposal
            .edits
            .iter()
            .map(|edit| (SheetId(edit.sheet), CellRef::new(edit.row, edit.col)))
            .collect();
        let cells = proposal
            .edits
            .iter()
            .map(|edit| {
                let (sheet, cell) = (SheetId(edit.sheet), CellRef::new(edit.row, edit.col));
                let visible = Some(sheet);
                ProposedCellChange {
                    address: CellAddress { sheet, cell },
                    a1: edit.a1.clone(),
                    input_before: shown_input(
                        &self.model,
                        sheet,
                        cell,
                        before_names.visible_from(visible),
                    )
                    .0,
                    input_after: shown_input(
                        &after,
                        sheet,
                        cell,
                        after_names.visible_from(visible),
                    )
                    .0,
                    value_before: value_at(&self.model, sheet, cell),
                    value_after: value_at(&after, sheet, cell),
                }
            })
            .collect();
        let mut recalculated: Vec<_> = recalc
            .changed
            .into_iter()
            .filter(|at| !edited.contains(at))
            .filter_map(|(sheet, cell)| {
                let value_before = value_at(&self.model, sheet, cell);
                let value_after = value_at(&after, sheet, cell);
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
        let (proposal, after, recalc) = self.proposal_outcome(id, calculation)?;
        let sheet_ref = after.sheet(sheet).ok_or(Error::SheetOutOfRange(sheet))?;
        let geometry = GridGeometry::new(sheet_ref, &after.styles);
        let (viewport, width, height) = png_viewport(sheet_ref, &geometry, options)?;
        let edited: HashSet<_> = proposal
            .edits
            .iter()
            .filter(|edit| edit.sheet == sheet.0)
            .map(|edit| CellRef::new(edit.row, edit.col))
            .collect();
        let runs = |at: CellRef| {
            if edited.contains(&at) {
                None
            } else {
                self.painted_text_runs(sheet, at)
            }
        };
        let limited: Vec<_> = recalc
            .limited_cells
            .iter()
            .map(|&(sheet, cell)| CellAddress { sheet, cell })
            .collect();
        let owner = sheet_ref.name.clone();
        let display_list = build_display_list_with_geometry_and_formats(
            &after,
            sheet,
            &viewport,
            &[],
            &geometry,
            None,
            &self.sheet_pictures(sheet),
            self.text_runs_lookup(&runs),
            |chart| self.outcome_chart_space(&after, &owner, chart),
            |rows, cols| {
                let (mut formats, _) = crate::conditional::Cache::default().effects(
                    (0, calculation.now_serial),
                    &limited,
                    &after,
                    sheet,
                    rows,
                    cols,
                    Budget::Complete,
                );
                self.keep_rich_text_fonts(sheet, &mut formats);
                formats
            },
        )?;
        let display_list = if options.scale == 1.0 {
            display_list
        } else {
            scaled(display_list, options.scale)
        };
        self.rasterize_display_list(&display_list, width, height, None)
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
        let package = self
            .source_package
            .as_ref()
            .ok_or_else(|| RenderError::ChartSourceUnavailable {
                part: chart.part.clone(),
            })?
            .facts();
        let bytes =
            package
                .chart_part_bytes(&chart.part)
                .ok_or_else(|| RenderError::ChartPartMissing {
                    part: chart.part.clone(),
                })?;
        let cached = self
            .chart_cache
            .lock()
            .unwrap_or_else(|e| e.into_inner())
            .plans
            .get(&chart.part)
            .cloned();
        let plan = cached.unwrap_or_else(|| Arc::new(ChartRefreshPlan::new(bytes)));
        plan.chart_space(&plan.refresh(model, owner), bytes, &model.styles.theme)
            .map(Arc::new)
            .ok_or_else(failed)
    }

    /// The pending proposal `id`, the model accepting it leaves, and that model's recalculation.
    fn proposal_outcome(
        &self,
        id: &str,
        options: CalculationOptions,
    ) -> Result<(Proposal, WorkbookModel, RecalcResult)> {
        let proposal = self.pending_proposal(id)?;
        self.refuse_stale_proposal(&proposal, false)?;
        let mut after = self.model.clone();
        self.stage_proposal(&proposal, &mut after, options)?;
        let (_, recalc) =
            rebuild_and_recalc_all_with_seed(&mut after, options.now_serial, self.rand_seed);
        Ok((proposal, after, recalc))
    }
}

fn value_at(model: &WorkbookModel, sheet: SheetId, cell: CellRef) -> CellValue {
    model
        .sheet(sheet)
        .and_then(|sheet| sheet.cell(cell))
        .map(|cell| cell.value.clone())
        .unwrap_or_default()
}
