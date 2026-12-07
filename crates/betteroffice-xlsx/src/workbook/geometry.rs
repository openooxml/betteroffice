use super::*;

#[derive(Default)]
struct SheetDelta {
    rows: BTreeSet<u32>,
    columns: BTreeSet<u32>,
    merges: bool,
    full: bool,
}

#[derive(Default)]
pub(super) struct GeometryDelta {
    sheets: HashMap<SheetId, SheetDelta>,
    full: bool,
}

pub(super) struct GeometryState {
    geometry: Arc<GridGeometry>,
    pending: SheetDelta,
    generation: u64,
}

impl Workbook {
    pub(super) fn geometry_delta(&self, ops: &[Op]) -> GeometryDelta {
        let mut delta = GeometryDelta::default();
        for op in ops {
            match op {
                Op::SetCell { sheet, at, .. } => {
                    delta.sheets.entry(*sheet).or_default().rows.insert(at.row);
                }
                Op::SetRowHeight { sheet, row, .. }
                | Op::SetRowVisibility { sheet, row, .. }
                | Op::RestoreRowDimension { sheet, row, .. } => {
                    delta.sheets.entry(*sheet).or_default().rows.insert(*row);
                }
                Op::SetColWidth { sheet, col, .. }
                | Op::SetColVisibility { sheet, col, .. }
                | Op::RestoreColDimension { sheet, col, .. } => {
                    delta.sheets.entry(*sheet).or_default().columns.insert(*col);
                }
                // a range op reports its whole span, so every track it can
                // reach is a cached width or height the delta must rewrite
                Op::SetColsVisibility {
                    sheet, col, count, ..
                } => {
                    delta
                        .sheets
                        .entry(*sheet)
                        .or_default()
                        .columns
                        .extend((*col).min(MAX_COLS)..col.saturating_add(*count).min(MAX_COLS));
                }
                Op::SetRowsVisibility {
                    sheet, row, count, ..
                } => {
                    delta
                        .sheets
                        .entry(*sheet)
                        .or_default()
                        .rows
                        .extend((*row).min(MAX_ROWS)..row.saturating_add(*count).min(MAX_ROWS));
                }
                Op::PatchRangeStyle { sheet, range, .. }
                | Op::SetRangeNumberFormat { sheet, range, .. }
                | Op::ApplyRangeFormat { sheet, range, .. } => {
                    delta
                        .sheets
                        .entry(*sheet)
                        .or_default()
                        .rows
                        .extend(range.start.row..=range.end.row);
                }
                Op::MergeCells { sheet, range } | Op::UnmergeCells { sheet, range } => {
                    let sheet_delta = delta.sheets.entry(*sheet).or_default();
                    sheet_delta.merges = true;
                    let rows = &mut sheet_delta.rows;
                    rows.insert(range.start.row);
                    if let Some(sheet) = self.model.sheet(*sheet) {
                        rows.extend(
                            sheet
                                .merges
                                .iter()
                                .filter(|merged| ranges_intersect(**merged, *range))
                                .map(|merged| merged.start.row),
                        );
                    }
                }
                Op::RestoreRowStyles { sheet, .. } => {
                    delta.sheets.entry(*sheet).or_default().full = true
                }
                Op::RestoreColStyles { .. }
                | Op::RestoreArrayFormula { .. }
                | Op::ClipArrayFormula { .. } => {}
                // a pane decides which tracks lie before its frozen band, so a pane
                // change rebuilds the geometry of a sheet whose view starts past A1.
                Op::SetFreezePane { sheet, .. } => {
                    if self.model.sheet(*sheet).is_some_and(|sheet| {
                        sheet
                            .format
                            .window
                            .top_left
                            .is_some_and(|at| at.row > 0 || at.col > 0)
                    }) {
                        delta.sheets.entry(*sheet).or_default().full = true;
                    }
                }
                Op::SetHyperlinks { .. }
                | Op::SetHyperlink { .. }
                | Op::RemoveHyperlink { .. }
                | Op::AddConditionalFormat { .. }
                | Op::RemoveConditionalFormat { .. }
                | Op::SetConditionalFormats { .. }
                | Op::SetAutoFilter { .. }
                | Op::RestoreAutoFilter { .. }
                | Op::SetCharts { .. }
                | Op::SetChartAnchor { .. }
                | Op::SetDefinedName { .. }
                | Op::DeleteDefinedName { .. }
                | Op::SetDefinedNames { .. }
                | Op::SetTables { .. } => {}
                // a move reorders tracks rather than shifting them, so every
                // cached row height, column width and extent on the sheet is
                // suspect; only a full rebuild of its geometry is exact
                Op::InsertRows { sheet, .. }
                | Op::DeleteRows { sheet, .. }
                | Op::InsertCols { sheet, .. }
                | Op::DeleteCols { sheet, .. }
                | Op::MoveRows { sheet, .. }
                | Op::MoveCols { sheet, .. } => delta.sheets.entry(*sheet).or_default().full = true,
                Op::AddSheet { .. }
                | Op::RemoveSheet { .. }
                | Op::MoveSheet { .. }
                | Op::RenameSheet { .. }
                | Op::RestoreSheet { .. }
                | Op::RestoreTableColumn { .. } => delta.full = true,
            }
        }
        delta
    }

    pub(super) fn queue_geometry_delta(&mut self, delta: GeometryDelta) {
        let cache = self
            .geometry_cache
            .get_mut()
            .unwrap_or_else(|error| error.into_inner());
        if delta.full {
            cache.clear();
            return;
        }
        for (sheet, delta) in delta.sheets {
            if delta.full {
                cache.remove(&sheet);
                continue;
            }
            if let Some(state) = cache.get_mut(&sheet) {
                state.pending.rows.extend(delta.rows);
                state.pending.columns.extend(delta.columns);
                state.pending.merges |= delta.merges;
            }
        }
    }

    pub(super) fn dirty_geometry_cells(&mut self, cells: &[(SheetId, CellRef)]) {
        let cache = self
            .geometry_cache
            .get_mut()
            .unwrap_or_else(|error| error.into_inner());
        for (sheet, at) in cells {
            if let Some(state) = cache.get_mut(sheet) {
                state.pending.rows.insert(at.row);
            }
        }
        if self
            .model
            .sheet(self.active_sheet)
            .is_some_and(|sheet| sheet.array_formulas().next().is_some())
        {
            self.invalidate_sheet_info();
            return;
        }
        let mut slot = self
            .sheet_info_cache
            .lock()
            .unwrap_or_else(|error| error.into_inner());
        let Some(cache) = slot.as_mut() else {
            return;
        };
        for (sheet, at) in cells {
            if *sheet != self.active_sheet {
                continue;
            }
            if self
                .model
                .sheet(*sheet)
                .and_then(|sheet| sheet.cell(*at))
                .is_some()
            {
                cache.extend_bounds(*at);
            } else if on_used_edge(cache.bounds, *at) {
                *slot = None;
                return;
            }
        }
    }

    pub(super) fn install_model_with_ops(
        &mut self,
        model: WorkbookModel,
        ops: &[Op],
        keeps_results: bool,
    ) -> Result<()> {
        let mut delta = self.geometry_delta(ops);
        if self.is_collaborative() {
            delta.full = true;
        }
        let old = &self.model.styles;
        let new = &model.styles;
        let normal =
            |styles: &Stylesheet| styles.font_for(0).or_else(|| styles.fonts.first()).cloned();
        delta.full |= !new.fonts.starts_with(&old.fonts)
            || !new.cell_xfs.starts_with(&old.cell_xfs)
            || normal(old) != normal(new)
            || self.model.sheets.len() != model.sheets.len()
            || self
                .model
                .sheets
                .iter()
                .zip(&model.sheets)
                .any(|(old, new)| old.format != new.format);
        if keeps_results {
            self.bump_model_epoch_keeping_results();
        } else {
            self.bump_model_epoch();
        }
        self.model = model;
        self.invalidate_sheet_info();
        self.queue_geometry_delta(delta);
        Ok(())
    }

    pub(super) fn clear_geometry(&mut self) {
        self.geometry_cache
            .get_mut()
            .unwrap_or_else(|error| error.into_inner())
            .clear();
    }

    pub(super) fn sheet_geometry(&self, sheet: SheetId) -> Result<Arc<GridGeometry>> {
        self.sheet_geometry_with_generation(sheet)
            .map(|(geometry, _)| geometry)
    }

    /// The screen grid shown from A1, every track at its size, and the cell its
    /// frozen band starts at: the cached grid and A1 unless a saved view puts
    /// tracks before the band.
    pub(super) fn whole_grid(&self, sheet: SheetId) -> Result<(Arc<GridGeometry>, CellRef)> {
        let geometry = self.sheet_geometry(sheet)?;
        let sheet_ref = self.sheet(sheet)?;
        let (rows, cols) = geometry.frozen_bands(sheet_ref);
        if rows.start > 0 || cols.start > 0 {
            let whole = GridGeometry::from_first_cell(sheet_ref, &self.model.styles);
            return Ok((Arc::new(whole), CellRef::new(rows.start, cols.start)));
        }
        Ok((geometry, CellRef::new(0, 0)))
    }

    pub(super) fn sheet_geometry_with_generation(
        &self,
        sheet: SheetId,
    ) -> Result<(Arc<GridGeometry>, u64)> {
        let sheet_ref = self.sheet(sheet)?;
        let mut cache = self
            .geometry_cache
            .lock()
            .unwrap_or_else(|error| error.into_inner());
        if let Some(state) = cache.get_mut(&sheet) {
            if !state.pending.rows.is_empty()
                || !state.pending.columns.is_empty()
                || state.pending.merges
            {
                let geometry = Arc::make_mut(&mut state.geometry);
                if std::mem::take(&mut state.pending.merges) {
                    geometry.update_merges(sheet_ref);
                }
                geometry.update_rows(
                    sheet_ref,
                    &self.model.styles,
                    std::mem::take(&mut state.pending.rows),
                );
                geometry.update_columns(
                    sheet_ref,
                    &self.model.styles,
                    std::mem::take(&mut state.pending.columns),
                );
                state.generation = state.generation.wrapping_add(1);
            }
            return Ok((Arc::clone(&state.geometry), state.generation));
        }
        xlsx_model::open_timing! {
            let _timing = xlsx_model::open_timing::span("geometry_build");
        }
        let geometry = Arc::new(GridGeometry::new(sheet_ref, &self.model.styles));
        cache.insert(
            sheet,
            GeometryState {
                geometry: Arc::clone(&geometry),
                pending: SheetDelta::default(),
                generation: 0,
            },
        );
        Ok((geometry, 0))
    }
}
