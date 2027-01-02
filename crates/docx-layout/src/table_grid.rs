//! DOCX table-grid geometry and column-width resolution.
//!
//! [`resolve_cell_grid`] is the single source of truth for which grid column a
//! cell occupies: measurement, painting and the row-break paginator all read it,
//! so they cannot disagree. It is deliberately width-free — callers multiply a
//! column index by their own (possibly scaled) widths.
//!
//! Column widths come from one of three algorithms, chosen by
//! `w:tblLayout`/the block's width algorithm:
//!
//! - **fixed** — normalize the declared grid, then apply the first row's
//!   preferred cell widths before fitting any explicit table width.
//! - **autofit** — accumulate per-column minimum and maximum content widths
//!   from every cell, bounded by preferred cell widths and the content budget.
//!   In a table that states no width, cell widths and a grid that both exceed
//!   the budget widen it, as in Word.
//!   Distribute room above minimums in proportion to column flex (`max - min`),
//!   or shrink minimums proportionally when they exceed the budget.
//! - otherwise — normalize the declared grid and uniformly scale it to an
//!   explicit table width when the two differ by more than a pixel. A table
//!   that declares no width of its own then lets [`content_sized_columns`] and
//!   [`grow_content_sized_columns`] widen the columns no cell prices, which is
//!   where Word re-measures and the stored `w:gridCol` goes stale.
//!
//! A width pair resolves through the preferred-width element, then the flat
//! value/type pair, then a raw pixel width. `pct` units are 50ths of a percent
//! (ECMA-376 §17.18.111, so 5000 means 100%); `dxa` and an absent type are twips
//! at 96 DPI. Automatic, zero, negative and NaN widths never resolve.

use std::ops::Range;

pub use ooxml_drawingml::normalize_table_column_widths;

use serde::Serialize;

use crate::cell_layout::table_compat_leading_shift;
use crate::measure_blocks::{DEFAULT_CELL_PADDING_X, DEFAULT_CELL_PADDING_Y};
use crate::types::{BoxEdges, LayoutBlock, Run, TableBlock, TableCell, TableRow};

/// Twips per inch.
const TWIPS_PER_INCH: f64 = 1440.0;
/// Pixels per inch at the standard 96 DPI assumption.
const PIXELS_PER_INCH: f64 = 96.0;

/// Converts twips to pixels at 96 DPI without reassociating arithmetic.
fn twips_to_pixels(twips: f64) -> f64 {
    (twips / TWIPS_PER_INCH) * PIXELS_PER_INCH
}

/// JS truthiness for a number: `0`, `-0` and `NaN` are falsy.
fn js_truthy(v: f64) -> bool {
    v != 0.0 && !v.is_nan()
}

/// Resolves twips or a percentage in 50ths of a percent to pixels.
pub fn resolve_table_width_px(
    value: Option<f64>,
    width_type: Option<&str>,
    parent_width: f64,
) -> Option<f64> {
    let value = value?;
    if !(value > 0.0) {
        return None;
    }
    if width_type == Some("pct") {
        return Some((parent_width * value) / 5000.0);
    }
    if width_type.is_none() || width_type == Some("dxa") {
        return Some(twips_to_pixels(value));
    }
    None
}

/// A cell with its resolved grid position (column index honoring spans).
#[derive(Debug, Clone, PartialEq, Eq, Serialize)]
#[serde(rename_all = "camelCase")]
pub struct ResolvedGridCell {
    pub row_index: usize,
    pub cell_index: usize,
    pub column_index: usize,
    pub col_span: usize,
    pub row_span: usize,
}

/// The columns that vertical merges from earlier rows take in the current row.
///
/// A merge is one rectangle however many rows and columns it claims, so its
/// cost does not grow with `w:gridSpan` or the number of merged rows.
#[derive(Default)]
pub(crate) struct MergedColumns {
    merges: Vec<VerticalMerge>,
    /// Disjoint, ascending column ranges taken in the current row.
    taken: Vec<Range<usize>>,
}

struct VerticalMerge {
    row_end: usize,
    columns: Range<usize>,
}

impl MergedColumns {
    /// Moves to `row`, the one after the rows whose merges were added so far.
    pub(crate) fn enter_row(&mut self, row: usize) {
        self.merges.retain(|merge| merge.row_end > row);
        self.taken.clear();
        self.taken
            .extend(self.merges.iter().map(|merge| merge.columns.clone()));
        self.taken.sort_unstable_by_key(|columns| columns.start);
        self.taken.dedup_by(|next, kept| {
            let joined = next.start <= kept.end;
            if joined {
                kept.end = kept.end.max(next.end);
            }
            joined
        });
    }

    /// The first column at or after `column` that no earlier row's merge takes.
    pub(crate) fn next_free(&self, column: usize) -> usize {
        let after = self.taken.partition_point(|columns| columns.end <= column);
        match self.taken.get(after) {
            Some(columns) if columns.start <= column => columns.end,
            _ => column,
        }
    }

    /// Takes `columns` from the row after the current one up to `row_end`.
    pub(crate) fn add(&mut self, row_end: usize, columns: Range<usize>) {
        self.merges.push(VerticalMerge { row_end, columns });
    }
}

/// Resolve every cell's grid column index.
///
/// A row starts at its `w:gridBefore` offset and skips any column a
/// vertically-merged cell from an earlier row still occupies; each cell then
/// claims `w:gridSpan` columns, or starts at its explicit grid position when
/// one is given. Spans are truncated and clamped (columns to 16384 rows to
/// 32768), so malformed input cannot blow up the grid.
pub fn resolve_cell_grid(table_block: &TableBlock) -> Vec<ResolvedGridCell> {
    let mut merged = MergedColumns::default();
    let mut out: Vec<ResolvedGridCell> = Vec::new();
    for row_index in 0..table_block.rows.len() {
        let cells = &table_block.rows[row_index].cells;
        merged.enter_row(row_index);
        let grid_before = table_block.rows[row_index].grid_before.unwrap_or(0);
        let mut column_index = merged.next_free(grid_before.min(16_384) as usize);
        for (cell_index, cell) in cells.iter().enumerate() {
            if let Some(grid_start) = cell.grid_start {
                column_index = column_index.max(grid_start.min(16_384) as usize);
            }
            let col_span = (cell.col_span.unwrap_or(1.0).trunc() as usize).clamp(1, 16_384);
            let row_span = (cell.row_span.unwrap_or(1.0).trunc() as usize).clamp(1, 32_768);
            out.push(ResolvedGridCell {
                row_index,
                cell_index,
                column_index,
                col_span,
                row_span,
            });
            if row_span > 1 {
                merged.add(row_index + row_span, column_index..column_index + col_span);
            }
            column_index = merged.next_free(column_index + col_span);
        }
    }
    out
}

/// Removes rows marked `w:hidden` (§17.4.20) that held only vanished runs when
/// read and still show nothing, as Word does when hidden text is not shown:
/// they take no height, paint nothing and leave the borders of the rows around
/// them as if they were never there. The mark only hides the end-of-row mark,
/// so a marked row with visible content stays, as does one that starts a
/// vertical merge continuing into a row that stays. A merge through a removed
/// row shrinks by it. A table left with no rows takes no space.
pub fn drop_hidden_rows(table: &mut TableBlock) {
    let mut dropped: Vec<bool> = table
        .rows
        .iter()
        .map(|row| {
            row.hidden == Some(true)
                && row.hidden_content_only == Some(true)
                && !row_shows_content(row)
        })
        .collect();
    if !dropped.contains(&true) {
        return;
    }
    let grid = resolve_cell_grid(table);
    // spans only reach down, so walking up settles each row once
    for cell in grid.iter().rev().filter(|cell| cell.row_span > 1) {
        let end = (cell.row_index + cell.row_span).min(dropped.len());
        if (cell.row_index + 1..end).any(|row| !dropped[row]) {
            dropped[cell.row_index] = false;
        }
    }
    if !dropped.contains(&true) {
        return;
    }
    for cell in grid
        .iter()
        .filter(|cell| cell.row_span > 1 && !dropped[cell.row_index])
    {
        let end = (cell.row_index + cell.row_span).min(dropped.len());
        let kept = (cell.row_index..end).filter(|row| !dropped[*row]).count();
        table.rows[cell.row_index].cells[cell.cell_index].row_span = Some(kept as f64);
    }
    let mut index = 0;
    table.rows.retain_mut(|row| {
        index += 1;
        row.source_row.get_or_insert(index as u64 - 1);
        !dropped[index - 1]
    });
}

/// Keeps every cell `row_spacing` pixels, by row, from each grid line around
/// it (`w:tblCellSpacing`), so that two cells are twice that far apart, and
/// twice that from the edges of the table. The grid columns and the rows
/// include the space: the padding of a cell grows by it.
pub fn space_cells(table: &mut TableBlock, row_spacing: &[f64]) {
    let columns = count_table_columns(table);
    let rows = table.rows.len();
    let spacing = |row: usize| row_spacing.get(row).copied().unwrap_or(0.0);
    for entry in resolve_cell_grid(table) {
        let last_row = (entry.row_index + entry.row_span).min(rows) - 1;
        let own = spacing(entry.row_index);
        let side = |spacing: f64, on_edge: bool| if on_edge { 2.0 * spacing } else { spacing };
        let start = side(own, entry.column_index == 0);
        let end = side(own, entry.column_index + entry.col_span >= columns);
        let (left, right) = if table.bidi == Some(true) {
            (end, start)
        } else {
            (start, end)
        };
        let space = BoxEdges {
            top: side(own, entry.row_index == 0),
            right,
            bottom: side(spacing(last_row), last_row + 1 == rows),
            left,
        };
        let cell = &mut table.rows[entry.row_index].cells[entry.cell_index];
        let padding = cell.padding.get_or_insert(BoxEdges {
            top: DEFAULT_CELL_PADDING_Y,
            right: DEFAULT_CELL_PADDING_X,
            bottom: DEFAULT_CELL_PADDING_Y,
            left: DEFAULT_CELL_PADDING_X,
        });
        padding.top += space.top;
        padding.right += space.right;
        padding.bottom += space.bottom;
        padding.left += space.left;
        cell.spacing = Some(space);
    }
}

fn row_shows_content(row: &TableRow) -> bool {
    row.cells
        .iter()
        .any(|cell| cell.blocks.iter().any(block_shows_content))
}

fn block_shows_content(block: &LayoutBlock) -> bool {
    match block {
        LayoutBlock::Paragraph(paragraph) => {
            paragraph.runs.iter().any(|run| match run {
                Run::Text(run) => !run.text.is_empty(),
                // a field with an empty result paints nothing unless layout computes it
                Run::Field(field) => {
                    matches!(field.field_type.as_str(), "PAGE" | "NUMPAGES")
                        || field
                            .raw_type
                            .as_deref()
                            .is_some_and(|kind| kind.eq_ignore_ascii_case("SEQ"))
                        || field
                            .fallback
                            .as_deref()
                            .is_some_and(|text| !text.is_empty())
                }
                _ => true,
            }) || paragraph.attrs.as_ref().is_some_and(|attrs| {
                attrs.shading.is_some()
                    || attrs.borders.is_some()
                    || (attrs.list_marker_hidden != Some(true)
                        && attrs
                            .list_marker
                            .as_deref()
                            .is_some_and(|marker| !marker.is_empty()))
            })
        }
        LayoutBlock::Table(table) => table
            .rows
            .iter()
            .any(|row| row_shows_content(row) || row.cells.iter().any(cell_paints)),
        LayoutBlock::SectionBreak(_) | LayoutBlock::PageBreak(_) | LayoutBlock::ColumnBreak(_) => {
            false
        }
        _ => true,
    }
}

/// A nested cell paints shading or a border line even with no content, by the
/// same tests the display list applies.
fn cell_paints(cell: &TableCell) -> bool {
    cell.background.is_some()
        || cell.borders.as_ref().is_some_and(|borders| {
            [&borders.top, &borders.right, &borders.bottom, &borders.left]
                .into_iter()
                .flatten()
                .any(|border| {
                    crate::display_list::border_paints(
                        border.style.as_deref(),
                        border.ooxml_style.as_deref(),
                        border.width,
                    )
                })
        })
}

/// Total grid columns: the furthest column any cell reaches, and every row's
/// own end plus its `w:gridAfter` skip.
pub fn count_table_columns(table_block: &TableBlock) -> usize {
    let rows = &table_block.rows;
    let mut ends: Vec<usize> = rows
        .iter()
        .map(|row| row.grid_before.unwrap_or(0) as usize)
        .collect();
    let mut count = 1usize;
    for cell in resolve_cell_grid(table_block) {
        let end = cell.column_index + cell.col_span;
        count = count.max(end);
        ends[cell.row_index] = ends[cell.row_index].max(end);
    }
    for (row, end) in rows.iter().zip(ends) {
        count = count.max(end + row.grid_after.unwrap_or(0) as usize);
    }
    count.min(16_384)
}

/// Resolves a width through the preferred element, then the flat value/type
/// pair, then a raw pixel width.
pub(crate) fn preferred_width_px(
    preferred: Option<&crate::types::PreferredWidth>,
    legacy_value: Option<f64>,
    legacy_type: Option<&str>,
    parent_width: f64,
    legacy_px: Option<f64>,
) -> Option<f64> {
    if preferred.is_some_and(|width| width.r#type.as_deref() == Some("auto")) {
        return None;
    }
    preferred
        .and_then(|width| {
            resolve_table_width_px(width.value, width.r#type.as_deref(), parent_width)
        })
        .or_else(|| {
            if legacy_type == Some("auto") {
                return None;
            }
            resolve_table_width_px(legacy_value, legacy_type, parent_width)
                .or_else(|| legacy_px.filter(|value| *value > 0.0))
        })
}

pub(crate) fn legacy_preferred_width_px(
    preferred: Option<&crate::types::PreferredWidth>,
    legacy_value: Option<f64>,
    legacy_type: Option<&str>,
    parent_width: f64,
    legacy_px: Option<f64>,
) -> Option<f64> {
    let resolve = |value, width_type: Option<&str>| {
        resolve_table_width_px(
            value,
            width_type.filter(|kind| *kind != "auto"),
            parent_width,
        )
    };
    preferred
        .and_then(|width| resolve(width.value, width.r#type.as_deref()))
        .or_else(|| resolve(legacy_value, legacy_type))
        .or_else(|| legacy_px.filter(|value| *value > 0.0))
}

fn resolved_table_width_type(table_block: &TableBlock, content_width: f64) -> Option<&str> {
    table_block
        .preferred_width
        .as_ref()
        .filter(|width| {
            resolve_table_width_px(width.value, width.r#type.as_deref(), content_width).is_some()
        })
        .map_or(table_block.width_type.as_deref(), |width| {
            width.r#type.as_deref()
        })
}

pub(crate) fn table_percentage_basis(table_block: &TableBlock, content_width: f64) -> f64 {
    if table_block.floating.is_some() {
        return content_width;
    }
    let justification = table_block.justification.as_deref();
    content_width
        + table_compat_leading_shift(
            justification,
            table_block.compatibility_mode,
            table_block.cell_margin_left,
        )
        + table_compat_leading_shift(
            justification,
            table_block.compatibility_mode,
            table_block.cell_margin_right,
        )
}

/// Raises a span's columns until they total `required`, sharing the shortfall
/// evenly. Columns already wide enough are left alone.
/// Raises the per-column floors a noWrap cell needs. A single column takes the
/// whole requirement; a merged cell keeps the proportions its columns already
/// have and adds only the part of the requirement their combined width lacks.
fn add_span_floor(floors: &mut [f64], widths: &[f64], start: usize, span: usize, required: f64) {
    let end = floors.len().min(widths.len()).min(start + span.max(1));
    if end - start.min(end) <= 1 {
        add_span_constraint(floors, start, span, required);
        return;
    }
    if !(required > 0.0) {
        return;
    }
    let current: f64 = widths[start..end].iter().sum();
    let count = (end - start) as f64;
    for column in start..end {
        let floor = if current >= required && current > 0.0 {
            widths[column] * required / current
        } else {
            widths[column] + (required - current) / count
        };
        floors[column] = floors[column].max(floor);
    }
}

fn add_span_constraint(widths: &mut [f64], start: usize, span: usize, required: f64) {
    if !(required > 0.0) || start >= widths.len() {
        return;
    }
    let end = widths.len().min(start + span.max(1));
    let current: f64 = widths[start..end].iter().sum();
    let deficit = required - current;
    if deficit <= 0.0 {
        return;
    }
    let share = deficit / (end - start).max(1) as f64;
    for width in &mut widths[start..end] {
        *width += share;
    }
}

/// Grows every column equally up to `target`. Never shrinks.
fn distribute_to_target(mut widths: Vec<f64>, target: f64) -> Vec<f64> {
    let current: f64 = widths.iter().sum();
    if target > current && !widths.is_empty() {
        let share = (target - current) / widths.len() as f64;
        for width in &mut widths {
            *width += share;
        }
    }
    widths
}

/// Fixed layout: only the first row's cells constrain the grid.
fn resolve_fixed_column_widths(
    table_block: &TableBlock,
    content_width: f64,
    col_count: usize,
    explicit_width_px: Option<f64>,
) -> Vec<f64> {
    let source = table_block
        .grid_widths
        .as_deref()
        .or(table_block.column_widths.as_deref())
        .unwrap_or(&[]);
    let mut widths = normalize_table_column_widths(
        source,
        col_count,
        explicit_width_px.unwrap_or(content_width),
    );
    let table_width = explicit_width_px.unwrap_or_else(|| widths.iter().sum());
    let mut has_cell_preferences = false;
    for grid_cell in resolve_cell_grid(table_block)
        .into_iter()
        .filter(|cell| cell.row_index == 0)
    {
        let Some(cell) = table_block.rows[0].cells.get(grid_cell.cell_index) else {
            continue;
        };
        if let Some(preferred) = preferred_width_px(
            cell.preferred_width.as_ref(),
            cell.width_value,
            cell.width_type.as_deref(),
            table_width,
            cell.width,
        ) {
            let start = grid_cell.column_index;
            let end = widths.len().min(start + grid_cell.col_span);
            if start >= end {
                continue;
            }
            has_cell_preferences = true;
            let total: f64 = widths[start..end].iter().sum();
            if total > preferred {
                let scale = preferred / total;
                for width in &mut widths[start..end] {
                    *width *= scale;
                }
            } else {
                add_span_constraint(&mut widths, start, grid_cell.col_span, preferred);
            }
        }
    }
    if let Some(target) = explicit_width_px {
        let total: f64 = widths.iter().sum();
        if total > target || (!has_cell_preferences && total > 0.0) {
            let scale = target / total;
            return widths.into_iter().map(|width| width * scale).collect();
        }
        return distribute_to_target(widths, target);
    }
    widths
}

/// Per-column minimum and maximum widths, and the total of the columns a
/// cell's stated width prices.
fn autofit_content_widths(
    table_block: &TableBlock,
    content_width: f64,
    col_count: usize,
    explicit_width_px: Option<f64>,
    content_widths: Option<&[Vec<Option<CellWidths>>]>,
    nowrap_base_minimums: bool,
) -> (Vec<f64>, Vec<f64>, f64) {
    let source = table_block
        .grid_widths
        .as_deref()
        .or(table_block.column_widths.as_deref())
        .unwrap_or(&[]);
    let base = normalize_table_column_widths(
        source,
        col_count,
        explicit_width_px.unwrap_or(content_width),
    );
    let mut minimums = vec![0.0; col_count];
    let mut constraints = Vec::new();
    for grid_cell in resolve_cell_grid(table_block) {
        let Some(cell) = table_block
            .rows
            .get(grid_cell.row_index)
            .and_then(|row| row.cells.get(grid_cell.cell_index))
        else {
            continue;
        };
        let preferred = preferred_width_px(
            cell.preferred_width.as_ref(),
            cell.width_value,
            cell.width_type.as_deref(),
            explicit_width_px.unwrap_or(0.0),
            cell.width,
        )
        .filter(|width| *width > 0.0);
        let width_type = cell
            .preferred_width
            .as_ref()
            .filter(|width| {
                width.r#type.as_deref() == Some("auto")
                    || resolve_table_width_px(width.value, width.r#type.as_deref(), 1.0).is_some()
            })
            .map(|width| width.r#type.as_deref())
            .unwrap_or(cell.width_type.as_deref());
        let natural_nowrap = cell.no_wrap == Some(true)
            && !matches!(cell.text_direction.as_deref(), Some("btLr" | "tbRl"));
        let percentage = if width_type == Some("pct") && !natural_nowrap {
            preferred_width_px(
                cell.preferred_width.as_ref(),
                cell.width_value,
                cell.width_type.as_deref(),
                1.0,
                cell.width,
            )
        } else {
            None
        };
        let measured = content_widths
            .and_then(|rows| rows.get(grid_cell.row_index))
            .and_then(|cells| cells.get(grid_cell.cell_index))
            .copied()
            .flatten();
        let max_content_width = cell.max_content_width.or(measured.map(|widths| widths.1));
        let mut minimum = cell
            .min_content_width
            .or(measured.map(|widths| widths.0))
            .unwrap_or(0.0)
            .max(0.0);
        if cell.no_wrap.unwrap_or(false) {
            let absolute =
                width_type == Some("dxa") || (width_type.is_none() && preferred.is_some());
            if absolute {
                minimum = minimum.max(preferred.unwrap_or(0.0));
            } else if nowrap_base_minimums {
                minimum = minimum.max(max_content_width.unwrap_or(0.0));
            }
        }
        let maximum = minimum.max(preferred.or(max_content_width).unwrap_or(0.0));
        constraints.push((grid_cell, minimum, maximum, preferred, percentage));
    }
    constraints.sort_by_key(|(cell, _, _, _, _)| (cell.col_span, cell.column_index));
    for (grid_cell, minimum, _, _, _) in &constraints {
        add_span_constraint(
            &mut minimums,
            grid_cell.column_index,
            grid_cell.col_span,
            *minimum,
        );
    }
    let mut maximums = minimums.clone();
    let mut preferences = minimums.clone();
    let mut stated_widths = vec![0.0; col_count];
    let mut priced = vec![false; col_count];
    for (grid_cell, _, maximum, preferred, _) in &constraints {
        add_span_constraint(
            &mut maximums,
            grid_cell.column_index,
            grid_cell.col_span,
            *maximum,
        );
        if let Some(preferred) = preferred {
            add_span_constraint(
                &mut preferences,
                grid_cell.column_index,
                grid_cell.col_span,
                *preferred,
            );
            add_span_constraint(
                &mut stated_widths,
                grid_cell.column_index,
                grid_cell.col_span,
                *preferred,
            );
            let end = col_count.min(grid_cell.column_index + grid_cell.col_span);
            if grid_cell.column_index < end {
                priced[grid_cell.column_index..end].fill(true);
            }
        }
    }
    for column in 0..col_count {
        if priced[column] {
            maximums[column] = preferences[column];
        }
        if minimums[column] <= 0.0 {
            minimums[column] = base[column].min(if maximums[column] > 0.0 {
                maximums[column]
            } else {
                base[column]
            });
        }
        maximums[column] = maximums[column].max(minimums[column]);
        if maximums[column] <= 0.0 {
            maximums[column] = base[column];
        }
    }
    if explicit_width_px.is_none() && constraints.iter().any(|(_, _, _, _, pct)| pct.is_some()) {
        let mut table_width: f64 = maximums.iter().sum();
        let mut percentages = vec![0.0; col_count];
        for (cell, _, _, _, percentage) in &constraints {
            let Some(percentage) = percentage else {
                continue;
            };
            let start = cell.column_index;
            let end = col_count.min(start + cell.col_span);
            if start >= end {
                continue;
            }
            let natural: f64 = maximums[start..end].iter().sum();
            table_width = table_width.max(natural / percentage);
            add_span_constraint(&mut percentages, start, cell.col_span, *percentage);
        }
        let percentage_total: f64 = percentages.iter().sum();
        let remaining_columns: Vec<usize> = (0..col_count)
            .filter(|column| percentages[*column] <= 0.0)
            .collect();
        if percentage_total < 1.0 {
            let natural: f64 = remaining_columns
                .iter()
                .map(|column| maximums[*column])
                .sum();
            table_width = table_width.max(natural / (1.0 - percentage_total));
        }
        table_width = table_width.min(content_width);
        let (_, resolved, _) = autofit_content_widths(
            table_block,
            content_width,
            col_count,
            Some(table_width),
            content_widths,
            nowrap_base_minimums,
        );
        maximums = resolved;
        if !remaining_columns.is_empty() {
            let total: f64 = maximums.iter().sum();
            let share = (table_width - total).max(0.0) / remaining_columns.len() as f64;
            for column in remaining_columns {
                maximums[column] += share;
            }
        } else if percentage_total < 1.0
            && minimums
                .iter()
                .zip(&percentages)
                .all(|(minimum, percentage)| *minimum / *percentage <= table_width)
        {
            let total: f64 = maximums.iter().sum();
            let share = (table_width - total).max(0.0) / percentage_total;
            for (width, percentage) in maximums.iter_mut().zip(&percentages) {
                *width += share * percentage;
            }
        }
    }
    let stated = (0..col_count)
        .filter(|column| priced[*column])
        .map(|column| stated_widths[column])
        .sum();
    (minimums, maximums, stated)
}

fn legacy_fixed_column_widths(
    table_block: &TableBlock,
    content_width: f64,
    col_count: usize,
    explicit_width_px: Option<f64>,
) -> Vec<f64> {
    let source = table_block
        .grid_widths
        .as_deref()
        .or(table_block.column_widths.as_deref())
        .unwrap_or(&[]);
    let mut widths = normalize_table_column_widths(
        source,
        col_count,
        explicit_width_px.unwrap_or(content_width),
    );
    for grid_cell in resolve_cell_grid(table_block)
        .into_iter()
        .filter(|cell| cell.row_index == 0)
    {
        let Some(cell) = table_block.rows[0].cells.get(grid_cell.cell_index) else {
            continue;
        };
        if let Some(preferred) = legacy_preferred_width_px(
            cell.preferred_width.as_ref(),
            cell.width_value,
            cell.width_type.as_deref(),
            explicit_width_px.unwrap_or(content_width),
            cell.width,
        ) {
            add_span_constraint(
                &mut widths,
                grid_cell.column_index,
                grid_cell.col_span,
                preferred,
            );
        }
    }
    explicit_width_px.map_or(widths.clone(), |target| {
        distribute_to_target(widths, target)
    })
}

fn legacy_autofit_column_widths(
    table_block: &TableBlock,
    content_width: f64,
    col_count: usize,
    explicit_width_px: Option<f64>,
    percentage_basis: f64,
) -> Vec<f64> {
    let source = table_block
        .grid_widths
        .as_deref()
        .or(table_block.column_widths.as_deref())
        .unwrap_or(&[]);
    let base = normalize_table_column_widths(
        source,
        col_count,
        explicit_width_px.unwrap_or(content_width),
    );
    let mut minimums = vec![0.0; col_count];
    let mut maximums = vec![0.0; col_count];
    for grid_cell in resolve_cell_grid(table_block) {
        let Some(cell) = table_block
            .rows
            .get(grid_cell.row_index)
            .and_then(|row| row.cells.get(grid_cell.cell_index))
        else {
            continue;
        };
        let preferred = legacy_preferred_width_px(
            cell.preferred_width.as_ref(),
            cell.width_value,
            cell.width_type.as_deref(),
            explicit_width_px.unwrap_or(content_width),
            cell.width,
        );
        let minimum = cell.min_content_width.unwrap_or(0.0).max(0.0);
        let maximum = minimum.max(cell.max_content_width.or(preferred).unwrap_or(0.0));
        add_span_constraint(
            &mut minimums,
            grid_cell.column_index,
            grid_cell.col_span,
            minimum,
        );
        add_span_constraint(
            &mut maximums,
            grid_cell.column_index,
            grid_cell.col_span,
            maximum,
        );
        if let Some(preferred) = preferred {
            add_span_constraint(
                &mut maximums,
                grid_cell.column_index,
                grid_cell.col_span,
                preferred,
            );
        }
    }
    for column in 0..col_count {
        if minimums[column] <= 0.0 {
            minimums[column] = base[column].min(if maximums[column] > 0.0 {
                maximums[column]
            } else {
                base[column]
            });
        }
        maximums[column] = maximums[column].max(minimums[column]);
        if maximums[column] <= 0.0 {
            maximums[column] = base[column];
        }
    }
    let min_total: f64 = minimums.iter().sum();
    let max_total: f64 = maximums.iter().sum();
    let width_type = resolved_table_width_type(table_block, content_width);
    let width_limit = if width_type == Some("pct") && explicit_width_px.is_some() {
        percentage_basis
    } else {
        content_width
    };
    let target = min_total.max(
        width_limit.min(explicit_width_px.unwrap_or(if max_total > 0.0 {
            max_total
        } else {
            content_width
        })),
    );
    if target >= max_total {
        return distribute_to_target(maximums, target);
    }
    let flex: Vec<f64> = maximums
        .iter()
        .zip(&minimums)
        .map(|(max, min)| (max - min).max(0.0))
        .collect();
    let flex_total: f64 = flex.iter().sum();
    let extra = (target - min_total).max(0.0);
    if flex_total <= 0.0 {
        return distribute_to_target(minimums, target);
    }
    minimums
        .into_iter()
        .enumerate()
        .map(|(index, min)| min + extra * flex[index] / flex_total)
        .collect()
}

/// The minimum and maximum width of a cell with its padding, then the minimums it keeps when the
/// nested tables in it that can shrink do so: with their words whole, and without regard to them.
pub(crate) type CellWidths = (f64, f64, [f64; 2]);

/// The stated width of a nested table that a cell makes room for.
pub(crate) fn nested_table_width(table: &TableBlock) -> Option<f64> {
    if table.width_type.as_deref() != Some("dxa")
        || table.floating.is_some()
        || table.indent.unwrap_or_default() != 0.0
    {
        return None;
    }
    resolve_table_width_px(table.width, Some("dxa"), 0.0).filter(|width| width.is_finite())
}

/// How much wider than its cell's content a nested table may be: up to compatibility mode 14 it
/// hangs into the cell margins by its own, on the right no further than `margin_right`.
pub(crate) fn nested_table_overhang(table: &TableBlock, margin_right: f64) -> f64 {
    let shift = |margin| {
        table_compat_leading_shift(
            table.justification.as_deref(),
            table.compatibility_mode,
            margin,
        )
    };
    shift(table.cell_margin_left) + shift(table.cell_margin_right).min(margin_right.max(0.0))
}

pub(crate) fn has_absolute_nested_table(table: &TableBlock) -> bool {
    table.width_type.as_deref() == Some("dxa")
        && table.rows.iter().flat_map(|row| &row.cells)
            .flat_map(|cell| &cell.blocks)
            .any(|block| matches!(block, LayoutBlock::Table(inner) if nested_table_width(inner).is_some()))
}

fn simple_cell(cell: &TableCell) -> bool {
    cell.col_span.unwrap_or(1.0) == 1.0
        && cell.row_span.unwrap_or(1.0) == 1.0
        && cell.grid_start.is_none()
        && cell.no_wrap != Some(true)
        && cell.text_direction.is_none()
}

fn wrapping_text(block: &LayoutBlock) -> bool {
    matches!(block, LayoutBlock::Paragraph(p) if p.runs.iter().all(|run|
        matches!(run, Run::Text(_) | Run::LineBreak(_))))
}

pub(crate) fn shrinkable_text_grid(table: &TableBlock) -> bool {
    let columns = table.rows.first().map_or(0, |row| row.cells.len());
    table
        .layout_mode
        .as_deref()
        .or(table.table_layout.as_deref())
        == Some("autofit")
        && nested_table_width(table).is_some()
        && table
            .grid_widths
            .as_ref()
            .or(table.column_widths.as_ref())
            .is_none_or(|widths| widths.len() <= columns)
        && table.rows.iter().all(|row| {
            row.cells.len() == columns
                && row.grid_before.unwrap_or(0) == 0
                && row.grid_after.unwrap_or(0) == 0
                && row
                    .cells
                    .iter()
                    .all(|cell| simple_cell(cell) && cell.blocks.iter().all(wrapping_text))
        })
}

/// Column widths that bring a nested table down to `limit`, or as near as its words allow: resolved
/// again for that width when the content is known, otherwise scaled.
pub(crate) fn narrow_nested_columns(
    table: &TableBlock,
    widths: &[f64],
    limit: f64,
    content_widths: Option<&[Vec<Option<CellWidths>>]>,
) -> Option<Vec<f64>> {
    if !shrinkable_text_grid(table) || table.rows.iter().any(|row| row.cells.len() != widths.len())
    {
        return None;
    }
    let total: f64 = widths.iter().sum();
    if !has_unknown_content_widths(table, content_widths) {
        let (minimums, ..) = autofit_content_widths(
            table,
            limit,
            widths.len(),
            Some(limit),
            content_widths,
            false,
        );
        let limit = limit.max(minimums.iter().sum());
        return (limit < total)
            .then(|| {
                autofit_column_widths(
                    table,
                    limit,
                    widths.len(),
                    Some(limit),
                    content_widths,
                    false,
                )
            })
            .flatten();
    }
    let scale = limit / total;
    let scaled: Vec<f64> = widths.iter().map(|width| width * scale).collect();
    table
        .rows
        .iter()
        .all(|row| {
            row.cells
                .iter()
                .zip(&scaled)
                .all(|(cell, width)| *width > crate::measure_blocks::cell_horizontal_padding(cell))
        })
        .then_some(scaled)
}

/// Column widths for a table whose cells hold tables with a width of their own: the width such a
/// table asks for gives way before the text and pictures in the other cells do.
fn fit_nested_columns(
    table: &TableBlock,
    minimums: &[f64],
    target: f64,
    content_widths: Option<&[Vec<Option<CellWidths>>]>,
    keep: usize,
) -> Option<Vec<f64>> {
    if !has_absolute_nested_table(table) {
        return None;
    }
    let mut floors = vec![0.0_f64; minimums.len()];
    for (row_index, row) in table.rows.iter().enumerate() {
        if row.cells.len() != floors.len() {
            return None;
        }
        for (index, (floor, cell)) in floors.iter_mut().zip(&row.cells).enumerate() {
            if !simple_cell(cell) {
                return None;
            }
            let padding = cell.padding.as_ref()?;
            let padding = padding.left + padding.right;
            let measured = content_widths
                .and_then(|rows| rows.get(row_index))
                .and_then(|cells| cells.get(index))
                .copied()
                .flatten();
            let mut required = padding;
            if let Some((_, _, minimums)) = measured {
                required = required.max(minimums[keep]);
            } else {
                for block in &cell.blocks {
                    match block {
                        LayoutBlock::Table(inner) if shrinkable_text_grid(inner) => (),
                        LayoutBlock::Image(image) if image.anchor.is_none() => {
                            required = required.max(image.width + padding);
                        }
                        block if wrapping_text(block) => {
                            required = required.max(cell.min_content_width.unwrap_or(0.0));
                        }
                        _ => required = required.max(cell.min_content_width?),
                    }
                }
            }
            *floor = floor.max(required);
        }
    }
    let reserved: f64 = floors.iter().sum();
    let flexible = minimums.iter().sum::<f64>() - reserved;
    if target < reserved
        || flexible <= 0.0
        || minimums
            .iter()
            .zip(&floors)
            .any(|(width, floor)| width < floor)
    {
        return None;
    }
    let share = (target - reserved) / flexible;
    let widths: Vec<f64> = minimums
        .iter()
        .zip(floors)
        .map(|(width, floor)| floor + (width - floor) * share)
        .collect();
    widths.iter().all(|width| *width > 0.0).then_some(widths)
}

fn autofit_column_widths(
    table_block: &TableBlock,
    content_width: f64,
    col_count: usize,
    explicit_width_px: Option<f64>,
    content_widths: Option<&[Vec<Option<CellWidths>>]>,
    nowrap_base_minimums: bool,
) -> Option<Vec<f64>> {
    let budget = table_width_budget(table_block, content_width);
    let (minimums, maximums, stated) = autofit_content_widths(
        table_block,
        budget,
        col_count,
        explicit_width_px,
        content_widths,
        nowrap_base_minimums,
    );
    let min_total: f64 = minimums.iter().sum();
    let max_total: f64 = maximums.iter().sum();
    let grid_total: f64 = table_block
        .grid_widths
        .as_deref()
        .or(table_block.column_widths.as_deref())
        .map_or(0.0, |grid| grid.iter().sum());
    let absolute = resolved_table_width_type(table_block, content_width) != Some("pct");
    let limit = match explicit_width_px {
        Some(width) if absolute => budget.max(width),
        Some(_) => budget,
        None => budget.max(stated.min(grid_total)),
    };
    let target = limit.min(
        min_total.max(explicit_width_px.unwrap_or(if max_total > 0.0 {
            max_total
        } else {
            budget
        })),
    );
    if target < min_total {
        if let Some(widths) = (0..2).find_map(|keep| {
            fit_nested_columns(table_block, &minimums, target, content_widths, keep)
        }) {
            return Some(widths);
        }
        let scale = target / min_total;
        let widths: Vec<f64> = minimums.into_iter().map(|width| width * scale).collect();
        for grid_cell in resolve_cell_grid(table_block) {
            let cell = &table_block.rows[grid_cell.row_index].cells[grid_cell.cell_index];
            let minimum = cell.min_content_width.or(content_widths
                .and_then(|rows| rows.get(grid_cell.row_index))
                .and_then(|cells| cells.get(grid_cell.cell_index))
                .copied()
                .flatten()
                .map(|widths| widths.0));
            let width: f64 = widths
                .iter()
                .skip(grid_cell.column_index)
                .take(grid_cell.col_span)
                .sum();
            if minimum.is_some_and(|minimum| width < minimum) {
                return None;
            }
        }
        return Some(widths);
    }
    if target >= max_total {
        return Some(distribute_to_target(maximums, target));
    }
    let flex: Vec<f64> = maximums
        .iter()
        .zip(&minimums)
        .map(|(max, min)| (max - min).max(0.0))
        .collect();
    let flex_total: f64 = flex.iter().sum();
    let extra = (target - min_total).max(0.0);
    if flex_total <= 0.0 {
        return Some(distribute_to_target(minimums, target));
    }
    Some(
        minimums
            .into_iter()
            .enumerate()
            .map(|(index, min)| min + extra * flex[index] / flex_total)
            .collect(),
    )
}

/// The width of a fitted column whose cells hold nothing and have no margins.
const EMPTY_COLUMN_WIDTH: f64 = 14.0;

/// Widths of together `budget` that hold the longest word of every cell, or `None` when no widths
/// do. Merged cells that overlap need the columns they share only once. No column gets narrower than
/// `empty`.
fn widths_holding_every_word(
    table: &TableBlock,
    used: &[bool],
    budget: f64,
    empty: f64,
) -> Option<Vec<f64>> {
    let count = used.len();
    let first = used.iter().position(|used| *used)?;
    let last = used.iter().rposition(|used| *used)?;
    let mut needs: Vec<(usize, usize, f64)> = (first..=last)
        .filter(|column| used[*column])
        .map(|column| (column, column + 1, empty))
        .collect();
    for entry in resolve_cell_grid(table) {
        let cell = &table.rows[entry.row_index].cells[entry.cell_index];
        let end = (entry.column_index + entry.col_span).min(count);
        needs.push((
            entry.column_index,
            end,
            cell.min_content_width.unwrap_or(0.0),
        ));
    }
    // The edges between the columns, once as far left and once as far right as every need allows.
    let mut left = vec![0.0_f64; count + 1];
    for edge in first + 1..=last + 1 {
        left[edge] = left[edge - 1];
        for &(start, _, need) in needs.iter().filter(|(_, end, _)| *end == edge) {
            left[edge] = left[edge].max(left[start] + need);
        }
    }
    if left[last + 1] > budget {
        return None;
    }
    left[last + 1..].fill(budget);
    let mut right = vec![budget; count + 1];
    for edge in (first + 1..=last).rev() {
        right[edge] = right[edge + 1];
        for &(_, end, need) in needs.iter().filter(|(start, _, _)| *start == edge) {
            right[edge] = right[edge].min(right[end] - need);
        }
    }
    right[..=first].fill(0.0);
    let edges: Vec<f64> = left
        .iter()
        .zip(&right)
        .map(|(a, b)| (a + b) / 2.0)
        .collect();
    Some(edges.windows(2).map(|edge| edge[1] - edge[0]).collect())
}

/// The widths autofit gives the columns of a table that states no widths and whose cells carry
/// their content widths, never wider together than the text area. Only the columns every row skips
/// keep their stored widths. `None` when those and the indent leave no room for the others.
pub(crate) fn content_only_column_widths(
    mut table: TableBlock,
    content_width: f64,
) -> Option<Vec<f64>> {
    let count = count_table_columns(&table);
    let mut used = vec![false; count];
    for cell in resolve_cell_grid(&table) {
        let columns = used.iter_mut().skip(cell.column_index);
        columns.take(cell.col_span).for_each(|used| *used = true);
    }
    let budget = table_width_budget(&table, content_width);
    let source = table.grid_widths.take().or(table.column_widths.take());
    let stored = normalize_table_column_widths(&source.unwrap_or_default(), count, budget);
    let skipped: f64 = (0..count).filter(|i| !used[*i]).map(|i| stored[i]).sum();
    let budget = budget - skipped;
    let needed = EMPTY_COLUMN_WIDTH * used.iter().filter(|used| **used).count() as f64;
    if budget < needed && (budget < content_width || budget <= 0.0) {
        return None;
    }
    // A skipped column takes no share of the room; zero would stand for an unknown width.
    let grid = used.iter().map(|used| match used {
        true => EMPTY_COLUMN_WIDTH,
        false => f64::MIN_POSITIVE,
    });
    table.column_widths = Some(grid.collect());
    let width = content_width - skipped;
    let mut widths =
        autofit_column_widths(&table, width, count, None, None, true).unwrap_or_else(|| {
            // Words come before the usual width of an empty column, which gets as much of it as fits.
            let holding = (1..=EMPTY_COLUMN_WIDTH as u32)
                .rev()
                .find_map(|empty| widths_holding_every_word(&table, &used, budget, empty.into()));
            if let Some(widths) = holding {
                return widths;
            }
            let (minimums, _, _) = autofit_content_widths(&table, budget, count, None, None, true);
            let total: f64 = minimums.iter().sum();
            minimums
                .into_iter()
                .map(|width| width * budget / total)
                .collect()
        });
    for column in (0..count).filter(|column| !used[*column]) {
        widths[column] = stored[column];
    }
    Some(widths)
}

fn table_indent(table_block: &TableBlock) -> f64 {
    if matches!(
        table_block.justification.as_deref(),
        Some("center" | "right")
    ) {
        return 0.0;
    }
    table_block
        .indent
        .filter(|value| value.is_finite())
        .unwrap_or(0.0)
        .max(0.0)
}

/// The available width after the table's applied indent.
fn table_width_budget(table_block: &TableBlock, content_width: f64) -> f64 {
    (content_width - table_indent(table_block)).max(0.0)
}

fn legacy_table_width_budget(table_block: &TableBlock, content_width: f64) -> f64 {
    (content_width - table_block.indent.unwrap_or(0.0).max(0.0)).max(0.0)
}

/// Grid columns whose width no cell states, for a table that states no width
/// of its own and whose resolved `widths` leave room in `content_width`.
///
/// Word sizes exactly these columns from their content, so the declared
/// `w:gridCol` is only a hint and goes stale whenever the content changes.
/// Empty under `w:tblLayout w:type="fixed"`, and whenever the declared
/// geometry already decides the answer.
pub fn content_sized_columns(
    table_block: &TableBlock,
    content_width: f64,
    widths: &[f64],
) -> Vec<usize> {
    if table_block.rows.is_empty() || widths.is_empty() {
        return Vec::new();
    }
    if table_block
        .width_algorithm
        .as_deref()
        .or(table_block.layout_mode.as_deref())
        == Some("fixed")
    {
        return Vec::new();
    }
    if legacy_preferred_width_px(
        table_block.preferred_width.as_ref(),
        table_block.width,
        table_block.width_type.as_deref(),
        content_width,
        None,
    )
    .is_some()
    {
        return Vec::new();
    }
    let total: f64 = widths.iter().sum();
    if !total.is_finite() || total >= legacy_table_width_budget(table_block, content_width) {
        return Vec::new();
    }
    let mut priced = vec![false; widths.len()];
    for grid_cell in resolve_cell_grid(table_block) {
        if grid_cell.col_span != 1 || grid_cell.column_index >= priced.len() {
            continue;
        }
        let Some(cell) = table_block
            .rows
            .get(grid_cell.row_index)
            .and_then(|row| row.cells.get(grid_cell.cell_index))
        else {
            continue;
        };
        if legacy_preferred_width_px(
            cell.preferred_width.as_ref(),
            cell.width_value,
            cell.width_type.as_deref(),
            content_width,
            cell.width,
        )
        .is_some()
        {
            priced[grid_cell.column_index] = true;
        }
    }
    (0..priced.len()).filter(|index| !priced[*index]).collect()
}

/// Raises each column toward `maximums[column]`, its widest unwrapped cell
/// content, spending only the room left inside the table's budget and sharing
/// that room in proportion to the demands when it cannot cover them all.
/// Columns never shrink, so a cell can only wrap onto fewer lines.
pub fn grow_content_sized_columns(
    table_block: &TableBlock,
    content_width: f64,
    maximums: &[f64],
    widths: &mut [f64],
) {
    let total: f64 = widths.iter().sum();
    let slack = legacy_table_width_budget(table_block, content_width) - total;
    if !(slack > 0.0) {
        return;
    }
    let demands: Vec<f64> = widths
        .iter()
        .enumerate()
        .map(|(index, width)| match maximums.get(index) {
            Some(maximum) if maximum.is_finite() => (maximum - width).max(0.0),
            _ => 0.0,
        })
        .collect();
    let demanded: f64 = demands.iter().sum();
    if !(demanded > 0.0) {
        return;
    }
    let share = (slack / demanded).min(1.0);
    for (width, demand) in widths.iter_mut().zip(&demands) {
        *width += demand * share;
    }
}

/// Whether the table's columns widen to fit their widest words, as Word's
/// autofit layout does: not under `w:tblLayout w:type="fixed"`, and only on
/// the legacy grid algorithm.
pub(crate) fn fits_columns_to_words(table_block: &TableBlock) -> bool {
    table_block
        .layout_mode
        .as_deref()
        .or(table_block.table_layout.as_deref())
        != Some("fixed")
        && table_block
            .width_algorithm
            .as_deref()
            .or(table_block.layout_mode.as_deref())
            .unwrap_or("legacy")
            == "legacy"
}

/// Raises each column narrower than `minimums[column]`, the widest word one of
/// its cells holds, and takes the room from the other columns in equal shares
/// that never cut one below its own minimum, so the table keeps its width. A
/// non-finite minimum pins its column: it neither grows nor gives. Returns
/// `false` and leaves `widths` alone when nothing needs room or the other
/// columns cannot spare it.
pub(crate) fn widen_columns_to_minimums(widths: &mut [f64], minimums: &[f64]) -> bool {
    let minimum = |column: usize| {
        minimums
            .get(column)
            .copied()
            .filter(|value| value.is_finite())
    };
    let needed: f64 = (0..widths.len())
        .filter_map(|column| Some((minimum(column)? - widths[column]).max(0.0)))
        .sum();
    if !(needed > WIDEN_TOLERANCE_PX) {
        return false;
    }
    let mut spare: Vec<f64> = (0..widths.len())
        .map(|column| match minimum(column) {
            Some(minimum) if minimum > widths[column] => 0.0,
            Some(minimum) => widths[column] - minimum,
            None => 0.0,
        })
        .collect();
    if spare.iter().sum::<f64>() < needed {
        return false;
    }
    for (column, width) in widths.iter_mut().enumerate() {
        if let Some(minimum) = minimum(column) {
            *width = width.max(minimum);
        }
    }
    let mut remaining = needed;
    while remaining > 1e-9 {
        let donors = spare.iter().filter(|room| **room > 1e-9).count();
        if donors == 0 {
            break;
        }
        let share = remaining / donors as f64;
        for (column, room) in spare.iter_mut().enumerate() {
            if *room > 1e-9 {
                let take = share.min(*room);
                widths[column] -= take;
                *room -= take;
                remaining -= take;
            }
        }
    }
    true
}

/// Shortfall below which a column is not widened: the line filler's own
/// rounding slack, not a word that fails to fit.
pub(crate) const WIDEN_TOLERANCE_PX: f64 = 0.001;

/// Resolves per-column pixel widths from the table's grid metadata and width
/// budget, per the module's three algorithms. Measures no cell content.
pub fn resolve_table_column_widths(table_block: &TableBlock, content_width: f64) -> Vec<f64> {
    resolve_table_column_widths_with_content(table_block, content_width, None)
}

fn recover_fixed_grid(table: &TableBlock) -> Option<Vec<f64>> {
    if table.table_layout.as_deref() != Some("fixed")
        || table.width_algorithm.is_some()
        || table.layout_mode.is_some()
        || table.grid_widths.as_ref().is_some_and(|v| !v.is_empty())
        || table.column_widths.as_ref().is_some_and(|v| !v.is_empty())
    {
        return None;
    }
    let whole_twips = |value: f64| (1.0..=1_000_000.0).contains(&value) && value.fract() == 0.0;
    let table_width = |kind: Option<&str>, value| match (kind, value) {
        (Some("auto" | "nil"), None | Some(0.0)) => Some(None),
        (Some("dxa"), Some(value)) if whole_twips(value) => Some(Some(value)),
        _ => None,
    };
    let has_flat = table.width_type.is_some() || table.width.is_some();
    let flat = if has_flat {
        table_width(table.width_type.as_deref(), table.width)?
    } else {
        None
    };
    let target = if let Some(width) = &table.preferred_width {
        let typed = table_width(width.r#type.as_deref(), width.value)?;
        if has_flat && flat != typed {
            return None;
        }
        typed
    } else {
        flat
    };
    if table
        .rows
        .iter()
        .any(|row| row.grid_before.unwrap_or(0) > 0 || row.grid_after.unwrap_or(0) > 0)
    {
        return None;
    }
    let grid = resolve_cell_grid(table);
    let count = grid
        .iter()
        .map(|cell| cell.column_index + cell.col_span)
        .max()?;
    if !(2..=16_384).contains(&count) {
        return None;
    }
    let mut widths = vec![0u64; count];
    for entry in &grid {
        let cell = &table.rows[entry.row_index].cells[entry.cell_index];
        let value = cell.width_value?;
        if entry.row_span > 1
            || cell.merge_continuation == Some(true)
            || cell.width_type.as_deref() != Some("dxa")
            || !whole_twips(value)
            || cell.preferred_width.as_ref().is_some_and(|width| {
                width.r#type.as_deref() != Some("dxa") || width.value != Some(value)
            })
        {
            return None;
        }
        if entry.col_span == 1 {
            widths[entry.column_index] = value as u64;
        }
    }
    let mut offsets = vec![0u64; count + 1];
    for (index, width) in widths.iter().enumerate() {
        if *width == 0 {
            return None;
        }
        offsets[index + 1] = offsets[index] + width;
    }
    for entry in &grid {
        let value = table.rows[entry.row_index].cells[entry.cell_index].width_value?;
        let start = entry.column_index;
        if offsets[start + entry.col_span] - offsets[start] != value as u64 {
            return None;
        }
    }
    let twips_per_pixel = TWIPS_PER_INCH / PIXELS_PER_INCH;
    let (numerator, denominator) = match target {
        Some(width) => (width, offsets[count] as f64 * twips_per_pixel),
        None => (1.0, twips_per_pixel),
    };
    Some(
        widths
            .into_iter()
            .map(|width| width as f64 * numerator / denominator)
            .collect(),
    )
}

fn legacy_table_column_widths(
    table_block: &TableBlock,
    content_width: f64,
    percentage_basis: f64,
) -> Vec<f64> {
    if let Some(widths) = recover_fixed_grid(table_block) {
        return widths;
    }
    let mut column_widths: Vec<f64> = table_block.column_widths.clone().unwrap_or_default();
    let explicit_width_px = legacy_preferred_width_px(
        table_block.preferred_width.as_ref(),
        table_block.width,
        table_block.width_type.as_deref(),
        percentage_basis,
        None,
    );
    let col_count = count_table_columns(table_block);
    let target_width = explicit_width_px.unwrap_or(content_width);

    let algorithm = table_block
        .width_algorithm
        .as_deref()
        .or(table_block.layout_mode.as_deref())
        .unwrap_or("legacy");
    if !table_block.rows.is_empty() && algorithm == "fixed" {
        return legacy_fixed_column_widths(
            table_block,
            content_width,
            col_count,
            explicit_width_px,
        );
    }
    if !table_block.rows.is_empty() && algorithm == "autofit" {
        return legacy_autofit_column_widths(
            table_block,
            content_width,
            col_count,
            explicit_width_px,
            percentage_basis,
        );
    }

    if !table_block.rows.is_empty() {
        column_widths = normalize_table_column_widths(&column_widths, col_count, target_width);
    }

    if !column_widths.is_empty()
        && let Some(explicit) = explicit_width_px
        && js_truthy(explicit)
    {
        let total: f64 = column_widths.iter().fold(0.0, |sum, &w| sum + w);
        if total > 0.0 && (total - explicit).abs() > 1.0 {
            let scale = explicit / total;
            column_widths = column_widths.into_iter().map(|w| w * scale).collect();
        }
    }

    column_widths
}

pub(crate) fn resolve_table_column_widths_with_content(
    table_block: &TableBlock,
    content_width: f64,
    content_widths: Option<&[Vec<Option<CellWidths>>]>,
) -> Vec<f64> {
    resolve_content_fitted_column_widths(table_block, content_width, content_widths).0
}

pub(crate) fn has_unknown_content_widths(
    table_block: &TableBlock,
    content_widths: Option<&[Vec<Option<CellWidths>>]>,
) -> bool {
    table_block.rows.iter().enumerate().any(|(row_index, row)| {
        row.cells.iter().enumerate().any(|(cell_index, cell)| {
            cell.grid_start.is_some()
                || match content_widths {
                    Some(rows) => rows
                        .get(row_index)
                        .and_then(|cells| cells.get(cell_index))
                        .is_none_or(Option::is_none),
                    None => cell.min_content_width.is_none() || cell.max_content_width.is_none(),
                }
        })
    })
}

/// Resolves widths and reports whether content-aware sizing was applied.
pub(crate) fn resolve_content_fitted_column_widths(
    table_block: &TableBlock,
    content_width: f64,
    content_widths: Option<&[Vec<Option<CellWidths>>]>,
) -> (Vec<f64>, bool) {
    resolve_content_fitted_column_widths_with_percentage_basis(
        table_block,
        content_width,
        table_percentage_basis(table_block, content_width),
        content_widths,
    )
}

pub(crate) fn resolve_content_fitted_column_widths_with_percentage_basis(
    table_block: &TableBlock,
    content_width: f64,
    percentage_basis: f64,
    content_widths: Option<&[Vec<Option<CellWidths>>]>,
) -> (Vec<f64>, bool) {
    let (mut widths, fitted) =
        resolve_base_column_widths(table_block, content_width, percentage_basis, content_widths);
    if has_unknown_content_widths(table_block, content_widths)
        || table_block
            .width_algorithm
            .as_deref()
            .or(table_block.layout_mode.as_deref())
            .or(table_block.table_layout.as_deref())
            == Some("fixed")
    {
        return (widths, fitted);
    }
    let source = table_block
        .grid_widths
        .as_deref()
        .or(table_block.column_widths.as_deref())
        .unwrap_or(&[]);
    let budget = table_width_budget(table_block, content_width).max(widths.iter().sum::<f64>());
    let mut transfer_ceilings = widths.clone();
    let mut minimums = widths.clone();
    let mut maximums = widths.clone();
    let mut donor_minimums = vec![0.0; widths.len()];
    let mut floors = vec![0.0; widths.len()];
    let mut declared = vec![false; widths.len()];
    let mut absolute = vec![false; widths.len()];
    let mut entries = resolve_cell_grid(table_block);
    entries.sort_by_key(|entry| (entry.col_span, entry.column_index));
    for entry in entries {
        let cell = &table_block.rows[entry.row_index].cells[entry.cell_index];
        let measured = content_widths
            .and_then(|rows| rows.get(entry.row_index))
            .and_then(|cells| cells.get(entry.cell_index))
            .copied()
            .flatten();
        let minimum = cell.min_content_width.or(measured.map(|widths| widths.0));
        if let Some(minimum) = minimum {
            add_span_constraint(
                &mut donor_minimums,
                entry.column_index,
                entry.col_span,
                minimum,
            );
        }
        let has_preference = cell.preferred_width.is_some()
            || cell.width_type.is_some()
            || cell.width_value.is_some()
            || cell.width.is_some();
        let width_type = cell
            .preferred_width
            .as_ref()
            .filter(|width| {
                matches!(width.r#type.as_deref(), Some("auto" | "nil"))
                    || resolve_table_width_px(width.value, width.r#type.as_deref(), 1.0).is_some()
            })
            .map(|width| width.r#type.as_deref())
            .unwrap_or(cell.width_type.as_deref());
        let preferred = preferred_width_px(
            cell.preferred_width.as_ref(),
            cell.width_value,
            cell.width_type.as_deref(),
            percentage_basis,
            cell.width,
        );
        let is_absolute =
            !matches!(width_type, Some("auto" | "nil" | "pct")) && preferred.is_some();
        if is_absolute {
            add_span_constraint(
                &mut transfer_ceilings,
                entry.column_index,
                entry.col_span,
                preferred.unwrap_or(0.0),
            );
        }
        let end = widths.len().min(entry.column_index + entry.col_span);
        for column in entry.column_index..end {
            declared[column] |= has_preference;
            absolute[column] |= is_absolute;
        }
        if cell.no_wrap != Some(true)
            || matches!(cell.text_direction.as_deref(), Some("btLr" | "tbRl"))
        {
            continue;
        }
        let maximum = cell.max_content_width.or(measured.map(|widths| widths.1));
        if let Some(minimum) = minimum {
            add_span_constraint(&mut minimums, entry.column_index, entry.col_span, minimum);
        }
        if let Some(maximum) = maximum {
            add_span_constraint(&mut maximums, entry.column_index, entry.col_span, maximum);
            add_span_floor(
                &mut floors,
                &widths,
                entry.column_index,
                entry.col_span,
                maximum,
            );
        }
    }
    for targets in [minimums, maximums] {
        let total: f64 = widths.iter().sum();
        let demand: f64 = targets
            .iter()
            .zip(&widths)
            .map(|(target, width)| (target - width).max(0.0))
            .sum();
        if demand > 0.0 {
            let share = ((budget - total).max(0.0) / demand).min(1.0);
            for (width, target) in widths.iter_mut().zip(targets) {
                *width += (target - *width).max(0.0) * share;
            }
        }
    }
    if !floors.iter().any(|floor| *floor > 0.0) {
        return (widths, fitted);
    }
    for column in 0..widths.len() {
        let grid_governs =
            !declared[column] && source.get(column).is_some_and(|width| *width > 0.0);
        if grid_governs {
            transfer_ceilings[column] = transfer_ceilings[column].max(source[column]);
        }
        donor_minimums[column] = if absolute[column] || grid_governs {
            widths[column].max(floors[column].min(transfer_ceilings[column]))
        } else {
            donor_minimums[column].max(floors[column])
        };
    }
    let needs_transfer = widths
        .iter()
        .zip(&donor_minimums)
        .any(|(width, minimum)| minimum - width > WIDEN_TOLERANCE_PX);
    if !widen_columns_to_minimums(&mut widths, &donor_minimums)
        && needs_transfer
        && floors.iter().sum::<f64>() > budget
        && resolved_table_width_type(table_block, content_width) == Some("pct")
        && table_block
            .width_algorithm
            .as_deref()
            .or(table_block.layout_mode.as_deref())
            .or(table_block.table_layout.as_deref())
            == Some("autofit")
        && absolute.iter().any(|absolute| !absolute)
        && table_block
            .rows
            .iter()
            .flat_map(|row| &row.cells)
            .all(|cell| {
                cell.no_wrap == Some(true)
                    && !matches!(cell.text_direction.as_deref(), Some("btLr" | "tbRl"))
            })
    {
        if source.len() == widths.len()
            && source.iter().all(|width| width.is_finite() && *width > 0.0)
            && source.iter().sum::<f64>() > budget
        {
            return (source.to_vec(), false);
        }
        return resolve_base_column_widths_with_nowrap_minimums(
            table_block,
            content_width,
            percentage_basis,
            content_widths,
            true,
        );
    }
    (widths, fitted)
}

fn resolve_base_column_widths(
    table_block: &TableBlock,
    content_width: f64,
    percentage_basis: f64,
    content_widths: Option<&[Vec<Option<CellWidths>>]>,
) -> (Vec<f64>, bool) {
    resolve_base_column_widths_with_nowrap_minimums(
        table_block,
        content_width,
        percentage_basis,
        content_widths,
        false,
    )
}

fn resolve_base_column_widths_with_nowrap_minimums(
    table_block: &TableBlock,
    content_width: f64,
    percentage_basis: f64,
    content_widths: Option<&[Vec<Option<CellWidths>>]>,
    nowrap_base_minimums: bool,
) -> (Vec<f64>, bool) {
    if has_unknown_content_widths(table_block, content_widths) {
        return (
            legacy_table_column_widths(table_block, content_width, percentage_basis),
            false,
        );
    }
    if let Some(widths) = recover_fixed_grid(table_block) {
        return (widths, true);
    }
    let mut column_widths: Vec<f64> = table_block.column_widths.clone().unwrap_or_default();
    let explicit_width_px = preferred_width_px(
        table_block.preferred_width.as_ref(),
        table_block.width,
        table_block.width_type.as_deref(),
        percentage_basis,
        None,
    );
    let col_count = count_table_columns(table_block);
    let target_width = explicit_width_px.unwrap_or(content_width);

    let algorithm = table_block
        .width_algorithm
        .as_deref()
        .or(table_block.layout_mode.as_deref())
        .or(table_block.table_layout.as_deref())
        .unwrap_or("legacy");
    if !table_block.rows.is_empty() && algorithm == "fixed" {
        return (
            resolve_fixed_column_widths(table_block, content_width, col_count, explicit_width_px),
            true,
        );
    }
    if !table_block.rows.is_empty() && algorithm == "autofit" {
        if let Some(widths) = autofit_column_widths(
            table_block,
            if resolved_table_width_type(table_block, content_width) == Some("pct")
                && explicit_width_px.is_some()
            {
                percentage_basis
            } else {
                content_width
            },
            col_count,
            explicit_width_px,
            content_widths,
            nowrap_base_minimums,
        ) {
            return (widths, true);
        }
        if column_widths.is_empty() {
            column_widths = table_block.grid_widths.clone().unwrap_or_default();
        }
    }

    if !table_block.rows.is_empty() {
        column_widths = normalize_table_column_widths(&column_widths, col_count, target_width);
    }

    if !column_widths.is_empty()
        && let Some(explicit) = explicit_width_px
        && js_truthy(explicit)
    {
        let total: f64 = column_widths.iter().fold(0.0, |sum, &w| sum + w);
        if total > 0.0 && (total - explicit).abs() > 1.0 {
            let scale = explicit / total;
            column_widths = column_widths.into_iter().map(|w| w * scale).collect();
        }
    }

    (column_widths, false)
}

/// Total pixel width: the resolved columns, else the explicit table width,
/// else the whole content-width budget.
pub fn resolve_table_total_width_px(table_block: &TableBlock, content_width: f64) -> f64 {
    let column_widths = resolve_table_column_widths(table_block, content_width);
    let explicit_width_px = preferred_width_px(
        table_block.preferred_width.as_ref(),
        table_block.width,
        table_block.width_type.as_deref(),
        table_percentage_basis(table_block, content_width),
        None,
    );
    let total = column_widths.iter().fold(0.0, |w, &cw| w + cw);
    if js_truthy(total) {
        return total;
    }
    if let Some(explicit) = explicit_width_px
        && js_truthy(explicit)
    {
        return explicit;
    }
    content_width
}

#[cfg(test)]
mod tests {
    use super::*;
    use serde_json::{Value, json};

    /// bun:test `toBeCloseTo(expected, digits)`: |actual - expected| < 0.5 * 10^-digits.
    fn assert_close_to(actual: f64, expected: f64, digits: i32) {
        assert!(
            (actual - expected).abs() < 0.5 * 10f64.powi(-digits),
            "expected {actual} to be close to {expected} ({digits} digits)"
        );
    }

    fn plain_cell() -> serde_json::Value {
        json!({ "id": 0, "blocks": [] })
    }

    fn table_with_column_widths(column_widths: Vec<f64>) -> TableBlock {
        let cells: Vec<serde_json::Value> = column_widths.iter().map(|_| plain_cell()).collect();
        serde_json::from_value(json!({
            "id": 0,
            "rows": [{ "id": 0, "cells": cells }],
            "columnWidths": column_widths,
        }))
        .unwrap()
    }

    #[test]
    fn nested_table_overhang_is_its_own_margins_up_to_mode_14() {
        let mut table = table_with_column_widths(vec![100.0]);
        table.width_type = Some("dxa".into());
        table.width = Some(1500.0);
        table.cell_margin_left = Some(2.0);
        table.cell_margin_right = Some(4.0);
        assert_eq!(nested_table_width(&table), Some(100.0));
        table.compatibility_mode = Some(14);
        assert_eq!(nested_table_overhang(&table, 10.0), 6.0);
        assert_eq!(nested_table_overhang(&table, 1.0), 3.0);
        table.justification = Some("center".into());
        assert_eq!(nested_table_overhang(&table, 10.0), 0.0);
        table.justification = None;
        table.compatibility_mode = Some(15);
        assert_eq!(nested_table_overhang(&table, 10.0), 0.0);
        table.indent = Some(10.0);
        assert!(nested_table_width(&table).is_none());
        table.indent = None;
        table.width_type = Some("pct".into());
        assert!(nested_table_width(&table).is_none());
    }

    #[test]
    fn dxa_twips_converted_to_pixels() {
        // 1440 twips = 1 inch = 96 px
        assert_close_to(
            resolve_table_width_px(Some(1440.0), Some("dxa"), 600.0).unwrap(),
            96.0,
            1,
        );
    }

    #[test]
    fn pct_fiftieths_of_a_percent_per_ecma_376() {
        assert_eq!(
            resolve_table_width_px(Some(2500.0), Some("pct"), 600.0),
            Some(300.0)
        );
        assert_eq!(
            resolve_table_width_px(Some(5000.0), Some("pct"), 600.0),
            Some(600.0)
        );
        // Small spec values must NOT be coerced to plain percent — `1` means 0.02%.
        assert_close_to(
            resolve_table_width_px(Some(1.0), Some("pct"), 5000.0).unwrap(),
            1.0,
            5,
        );
    }

    fn percentage_width_uses_word_compatibility_and_outer_cell_margins(algorithm: Option<&str>) {
        for (mode, percentage, left, right, expected) in [
            (14, 5000, 7.2, 7.2, 568.6),
            (14, 2500, 7.2, 7.2, 284.3),
            (14, 5000, 0.0, 0.0, 554.2),
            (14, 5000, 20.0 / 3.0, 40.0 / 3.0, 574.2),
            (14, 5000, 80.0 / 3.0, 40.0, 620.8666666666667),
            (15, 5000, 7.2, 7.2, 554.2),
            (15, 2500, 7.2, 7.2, 277.1),
        ] {
            for preferred in [false, true] {
                let mut value = json!({
                    "id": 0, "compatibilityMode": mode,
                    "cellMarginLeft": left, "cellMarginRight": right,
                    "widthAlgorithm": algorithm,
                    "columnWidths": [100, 100], "rows": [{"id": 1, "cells": [
                        {"id": 2, "blocks": [], "minContentWidth": 20, "maxContentWidth": 400,
                         "padding": {"top": 0, "bottom": 0, "left": left, "right": 0}},
                        {"id": 3, "blocks": [], "minContentWidth": 20, "maxContentWidth": 400,
                         "padding": {"top": 0, "bottom": 0, "left": 0, "right": right}}
                    ]}]
                });
                if preferred {
                    value["preferredWidth"] = json!({"type": "pct", "value": percentage});
                } else {
                    value["width"] = json!(percentage);
                    value["widthType"] = json!("pct");
                }
                let table: TableBlock = serde_json::from_value(value).unwrap();
                let actual: f64 = resolve_table_column_widths(&table, 554.2).iter().sum();
                assert_close_to(actual, expected, 6);
                assert_close_to(resolve_table_total_width_px(&table, 554.2), expected, 6);
            }
        }
    }

    #[test]
    fn percentage_width_tc_mar_only_keeps_content_basis() {
        for algorithm in [None, Some("autofit"), Some("fixed")] {
            let table: TableBlock = serde_json::from_value(json!({
                "id": 0, "compatibilityMode": 14,
                "cellMarginLeft": 0, "cellMarginRight": 0,
                "width": 5000, "widthType": "pct", "widthAlgorithm": algorithm,
                "columnWidths": [100, 100], "rows": [{"id": 1, "cells": [
                    {"id": 2, "blocks": [], "minContentWidth": 20, "maxContentWidth": 400,
                     "padding": {"top": 0, "bottom": 0, "left": 7.2, "right": 0}},
                    {"id": 3, "blocks": [], "minContentWidth": 20, "maxContentWidth": 400,
                     "padding": {"top": 0, "bottom": 0, "left": 0, "right": 7.2}}
                ]}]
            }))
            .unwrap();
            let actual: f64 = resolve_table_column_widths(&table, 554.2).iter().sum();
            assert_close_to(actual, 554.2, 6);
            assert_close_to(resolve_table_total_width_px(&table, 554.2), 554.2, 6);
        }
    }

    #[test]
    fn percentage_width_legacy_matches_word() {
        percentage_width_uses_word_compatibility_and_outer_cell_margins(None);
    }

    #[test]
    fn percentage_width_explicit_autofit_matches_word() {
        percentage_width_uses_word_compatibility_and_outer_cell_margins(Some("autofit"));
    }

    #[test]
    fn percentage_width_fixed_matches_word() {
        percentage_width_uses_word_compatibility_and_outer_cell_margins(Some("fixed"));
    }

    fn percentage_width_mode_14_keeps_content_basis(justification: Option<&str>, floating: bool) {
        for algorithm in [None, Some("autofit"), Some("fixed")] {
            for (percentage, expected) in [(5000, 554.2), (2500, 277.1)] {
                for preferred in [false, true] {
                    let mut value = json!({
                        "id": 0, "compatibilityMode": 14, "justification": justification,
                        "cellMarginLeft": 7.2, "cellMarginRight": 14.4,
                        "widthAlgorithm": algorithm,
                        "columnWidths": [100, 100], "rows": [{"id": 1, "cells": [
                            {"id": 2, "blocks": [], "minContentWidth": 20, "maxContentWidth": 400,
                             "padding": {"top": 0, "bottom": 0, "left": 7.2, "right": 0}},
                            {"id": 3, "blocks": [], "minContentWidth": 20, "maxContentWidth": 400,
                             "padding": {"top": 0, "bottom": 0, "left": 0, "right": 14.4}}
                        ]}]
                    });
                    if floating {
                        value["floating"] = json!({
                            "horzAnchor": "margin", "vertAnchor": "text",
                            "tblpXSpec": "left", "tblpY": 0
                        });
                    }
                    if preferred {
                        value["preferredWidth"] = json!({"type": "pct", "value": percentage});
                    } else {
                        value["width"] = json!(percentage);
                        value["widthType"] = json!("pct");
                    }
                    let mut table: TableBlock = serde_json::from_value(value).unwrap();
                    let actual: f64 = resolve_table_column_widths(&table, 554.2).iter().sum();
                    assert_close_to(actual, expected, 6);
                    assert_close_to(resolve_table_total_width_px(&table, 554.2), expected, 6);
                    table.column_widths = Some(vec![100.0, f64::NAN]);
                    assert_close_to(resolve_table_total_width_px(&table, 554.2), expected, 6);
                }
            }
        }
    }

    #[test]
    fn percentage_width_center_mode_14_keeps_content_basis() {
        percentage_width_mode_14_keeps_content_basis(Some("center"), false);
    }

    #[test]
    fn percentage_width_right_mode_14_keeps_content_basis() {
        percentage_width_mode_14_keeps_content_basis(Some("right"), false);
    }

    #[test]
    fn percentage_width_floating_mode_14_keeps_content_basis() {
        percentage_width_mode_14_keeps_content_basis(Some("left"), true);
        percentage_width_mode_14_keeps_content_basis(None, true);
    }

    #[test]
    fn percentage_width_total_fallback_matches_word() {
        for (mode, expected) in [(14, 568.6), (15, 554.2)] {
            for preferred in [false, true] {
                let mut table: TableBlock = serde_json::from_value(json!({
                    "id": 0, "compatibilityMode": mode,
                    "cellMarginLeft": 7.2, "cellMarginRight": 7.2,
                    "rows": [{"id": 1, "cells": [
                        {"id": 2, "blocks": [], "padding": {"top": 0, "bottom": 0, "left": 7.2, "right": 0}},
                        {"id": 3, "blocks": [], "padding": {"top": 0, "bottom": 0, "left": 0, "right": 7.2}}
                    ]}]
                })).unwrap();
                table.column_widths = Some(vec![100.0, f64::NAN]);
                if preferred {
                    table.preferred_width = Some(
                        serde_json::from_value(json!({"type": "pct", "value": 5000})).unwrap(),
                    );
                } else {
                    table.width = Some(5000.0);
                    table.width_type = Some("pct".to_owned());
                }
                assert_close_to(resolve_table_total_width_px(&table, 554.2), expected, 6);
            }
        }
    }

    #[test]
    fn non_percentage_widths_ignore_the_compat_cell_margin_basis() {
        for mode in [14, 15] {
            for algorithm in [None, Some("autofit"), Some("fixed")] {
                for width_type in [None, Some("dxa"), Some("auto")] {
                    for preferred in [
                        serde_json::Value::Null,
                        json!({"type": width_type, "value": 10000}),
                        json!({"type": "pct", "value": 0}),
                    ] {
                        let table: TableBlock = serde_json::from_value(json!({
                            "id": 0, "compatibilityMode": mode, "widthAlgorithm": algorithm,
                            "cellMarginLeft": 7.2, "cellMarginRight": 7.2,
                            "width": 10000, "widthType": width_type, "preferredWidth": preferred,
                            "columnWidths": [100, 100], "rows": [{"id": 1, "cells": [
                                {"id": 2, "blocks": [], "minContentWidth": 20, "maxContentWidth": 400,
                                 "padding": {"top": 0, "bottom": 0, "left": 7.2, "right": 0}},
                                {"id": 3, "blocks": [], "minContentWidth": 20, "maxContentWidth": 400,
                                 "padding": {"top": 0, "bottom": 0, "left": 0, "right": 7.2}}
                            ]}]
                        })).unwrap();
                        let expected = if width_type != Some("auto") {
                            2000.0 / 3.0
                        } else if algorithm == Some("autofit") {
                            554.2
                        } else {
                            200.0
                        };
                        let actual: f64 = resolve_table_column_widths(&table, 554.2).iter().sum();
                        assert_close_to(actual, expected, 6);
                        assert_close_to(resolve_table_total_width_px(&table, 554.2), expected, 6);
                    }
                }
            }
        }
    }

    #[test]
    fn zero_negative_undefined_width_returns_none() {
        assert_eq!(resolve_table_width_px(Some(0.0), Some("dxa"), 600.0), None);
        assert_eq!(
            resolve_table_width_px(Some(-10.0), Some("dxa"), 600.0),
            None
        );
        assert_eq!(resolve_table_width_px(None, Some("dxa"), 600.0), None);
    }

    #[test]
    fn unrecognized_width_type_returns_none() {
        assert_eq!(
            resolve_table_width_px(Some(1440.0), Some("nil"), 600.0),
            None
        );
    }

    #[test]
    fn automatic_width_ignores_nonzero_values() {
        assert_eq!(
            resolve_table_width_px(Some(4500.0), Some("auto"), 600.0),
            None
        );
    }

    #[test]
    fn total_width_sums_explicit_column_widths() {
        assert_eq!(
            resolve_table_total_width_px(&table_with_column_widths(vec![200.0, 300.0]), 800.0),
            500.0
        );
    }

    #[test]
    fn total_width_falls_back_to_content_width_for_an_empty_table() {
        let empty: TableBlock = serde_json::from_value(json!({
            "id": 0,
            "rows": [],
            "columnWidths": [],
        }))
        .unwrap();
        assert_eq!(resolve_table_total_width_px(&empty, 640.0), 640.0);
    }

    /// Resolves the grid with one occupied set per row, as a plain model of it.
    fn resolve_by_column_sets(block: &TableBlock) -> Vec<ResolvedGridCell> {
        let mut occupied = std::collections::BTreeSet::new();
        let mut out = Vec::new();
        for (row_index, row) in block.rows.iter().enumerate() {
            let mut column_index = row.grid_before.unwrap_or(0) as usize;
            while occupied.contains(&(row_index, column_index)) {
                column_index += 1;
            }
            for (cell_index, cell) in row.cells.iter().enumerate() {
                if let Some(start) = cell.grid_start {
                    column_index = column_index.max(start as usize);
                }
                let col_span = cell.col_span.unwrap_or(1.0) as usize;
                let row_span = cell.row_span.unwrap_or(1.0) as usize;
                out.push(ResolvedGridCell {
                    row_index,
                    cell_index,
                    column_index,
                    col_span,
                    row_span,
                });
                for row in row_index + 1..row_index + row_span {
                    occupied.extend((column_index..column_index + col_span).map(|c| (row, c)));
                }
                column_index += col_span;
                while occupied.contains(&(row_index, column_index)) {
                    column_index += 1;
                }
            }
        }
        out
    }

    #[test]
    fn merged_columns_resolve_like_a_set_of_occupied_columns() {
        let mut rng = crate::utf16_index::generated::Rng::new(7);
        for _ in 0..2_000 {
            let rows: Vec<Value> = (0..1 + rng.below(7))
                .map(|row| {
                    let cells: Vec<Value> = (0..rng.below(6))
                        .map(|cell| {
                            let mut value = plain_cell();
                            value["id"] = json!(row * 10 + cell);
                            value["colSpan"] = json!(1 + rng.below(4));
                            value["rowSpan"] = json!(1 + rng.below(4));
                            if rng.below(6) == 0 {
                                value["gridStart"] = json!(rng.below(12));
                            }
                            value
                        })
                        .collect();
                    json!({ "id": 1_000 + row, "cells": cells, "gridBefore": rng.below(3) })
                })
                .collect();
            let block: TableBlock = serde_json::from_value(json!({
                "id": 1, "rows": rows, "gridWidths": [50.0, 50.0],
            }))
            .unwrap();
            assert_eq!(resolve_cell_grid(&block), resolve_by_column_sets(&block));
        }
    }

    #[test]
    fn resolves_grid_positions_for_vertically_merged_cells() {
        let block: TableBlock = serde_json::from_value(json!({
            "id": 0,
            "rows": [
                { "id": 0, "cells": [{ "id": 0, "blocks": [], "rowSpan": 3 }, plain_cell()] },
                { "id": 1, "cells": [plain_cell()] },
                { "id": 2, "cells": [plain_cell()] },
            ],
            "columnWidths": [100.0, 100.0],
        }))
        .unwrap();
        let g = |row_index, cell_index, column_index, col_span, row_span| ResolvedGridCell {
            row_index,
            cell_index,
            column_index,
            col_span,
            row_span,
        };
        assert_eq!(
            resolve_cell_grid(&block),
            vec![
                g(0, 0, 0, 1, 3),
                g(0, 1, 1, 1, 1),
                g(1, 0, 1, 1, 1),
                g(2, 0, 1, 1, 1),
            ]
        );
    }

    #[test]
    fn sparse_rows_and_explicit_grid_starts_define_the_grid() {
        let block: TableBlock = serde_json::from_value(json!({
            "id": 0,
            "rows": [{
                "id": 0,
                "gridBefore": 2,
                "gridAfter": 1,
                "cells": [{ "id": 0, "blocks": [], "gridStart": 3, "colSpan": 2 }],
            }],
        }))
        .unwrap();
        let resolved = resolve_cell_grid(&block);
        assert_eq!(resolved[0].column_index, 3);
        assert_eq!(count_table_columns(&block), 6);
    }

    #[test]
    fn fixed_layout_honors_first_row_cell_preferred_width_without_uniform_scaling() {
        let block: TableBlock = serde_json::from_value(json!({
            "id": 0,
            "rows": [{ "id": 0, "cells": [
                { "id": 0, "blocks": [], "minContentWidth": 0, "maxContentWidth": 0, "preferredWidth": { "value": 3000, "type": "dxa" } },
                { "id": 1, "blocks": [], "minContentWidth": 0, "maxContentWidth": 0 }
            ] }],
            "gridWidths": [100, 100],
            "layoutMode": "fixed",
        }))
        .unwrap();
        assert_eq!(
            resolve_table_column_widths(&block, 600.0),
            vec![200.0, 100.0]
        );
    }

    fn gridless_rows(widths: &[u32]) -> TableBlock {
        let row = |id: usize| {
            let cells: Vec<_> = widths
                .iter()
                .enumerate()
                .map(|(index, width)| {
                    json!({
                        "id": id * widths.len() + index, "blocks": [],
                        "widthType": "dxa", "widthValue": width
                    })
                })
                .collect();
            json!({"id": id, "cells": cells})
        };
        serde_json::from_value(json!({
            "id": 0, "tableLayout": "fixed", "rows": [row(0), row(1)]
        }))
        .unwrap()
    }

    fn assert_recovered_widths(table: &TableBlock, expected: &[f64]) {
        let recovered = recover_fixed_grid(table).unwrap();
        assert_eq!(recovered.len(), expected.len(), "{table:?}");
        for (&actual, &width) in recovered.iter().zip(expected) {
            assert_close_to(actual, width, 9);
        }
        let measured: Vec<_> = table
            .rows
            .iter()
            .map(|row| vec![Some((10.0, 10.0, [10.0; 2])); row.cells.len()])
            .collect();
        let unknown = resolve_table_column_widths(table, 624.0);
        let known = resolve_table_column_widths_with_content(table, 624.0, Some(&measured));
        assert_eq!(known, unknown, "{table:?}");
        assert_eq!(known, recovered, "{table:?}");
    }

    #[test]
    fn gridless_tables_recover_only_consistent_fixed_widths_with_or_without_measurements() {
        let mut table_widths = Vec::new();
        for (kind, value, valid) in [
            (None, None, true),
            (None, Some(9000.0), false),
            (Some("nil"), None, true),
            (Some("auto"), Some(0.0), true),
            (Some("auto"), Some(9000.0), false),
            (Some("dxa"), Some(9000.0), true),
            (Some("pct"), Some(5000.0), false),
        ] {
            let flat_dxa = kind == Some("dxa");
            let absent = kind.is_none() && value.is_none();
            for typed in [
                None,
                Some(("nil", None)),
                Some(("auto", Some(0.0))),
                Some(("dxa", Some(9000.0))),
                Some(("dxa", Some(6000.0))),
            ] {
                let (compatible, target) = match typed {
                    Some(("dxa", width)) => (absent || (flat_dxa && value == width), width),
                    Some(_) => (!flat_dxa, None),
                    None => (true, value.filter(|_| flat_dxa)),
                };
                let preferred = typed.map(|(unit, value)| crate::types::PreferredWidth {
                    r#type: Some(unit.into()),
                    value,
                });
                table_widths.push((kind, value, preferred, valid && compatible, target));
            }
        }
        let gaps = [(0usize, 0, 0), (0, 1, 0), (0, 0, 1), (1, 1, 0), (1, 0, 1)];
        let merges = [(None, None), (Some(2.0), None), (None, Some(true))];
        let cell_widths = [
            (Some("dxa"), Some(1500.0), None, true),
            (Some("dxa"), Some(1500.0), Some(1500.0), true),
            (None, None, None, false),
            (Some("dxa"), Some(1500.5), None, false),
            (Some("pct"), Some(1500.0), None, false),
            (Some("dxa"), Some(1500.0), Some(2000.0), false),
            (Some("dxa"), Some(1501.0), None, false),
        ];
        for layout in ["fixed", "autofit"] {
            for columns in 1..=5 {
                let column_twips = &[1500, 4500, 2000, 3000, 4360][..columns];
                let sum = f64::from(column_twips.iter().sum::<u32>());
                let expected_widths = |target: Option<f64>| {
                    column_twips
                        .iter()
                        .map(|&twips| {
                            let twips = f64::from(twips);
                            target.map_or(twips, |width| twips * width / sum) / 15.0
                        })
                        .collect::<Vec<_>>()
                };
                for span in [false, true] {
                    if span && columns == 1 {
                        continue;
                    }
                    let mut base = gridless_rows(column_twips);
                    base.table_layout = Some(layout.into());
                    if span {
                        base.rows[0].cells.remove(1);
                        base.rows[0].cells[0].col_span = Some(2.0);
                        base.rows[0].cells[0].width_value = Some(6000.0);
                    }
                    for (row, before, after) in gaps {
                        for (row_span, continuation) in merges {
                            let mut table = base.clone();
                            table.rows[row].grid_before = Some(before);
                            table.rows[row].grid_after = Some(after);
                            table.rows[0].cells.last_mut().unwrap().row_span = row_span;
                            table.rows[1].cells[0].merge_continuation = continuation;
                            for (unit, twips, preferred, valid_cell) in cell_widths {
                                let cell = &mut table.rows[1].cells[0];
                                cell.width_type = unit.map(str::to_owned);
                                cell.width_value = twips;
                                cell.preferred_width =
                                    preferred.map(|value| crate::types::PreferredWidth {
                                        r#type: Some("dxa".into()),
                                        value: Some(value),
                                    });
                                let valid_rows = layout == "fixed"
                                    && columns >= 2
                                    && before == 0
                                    && after == 0
                                    && row_span.is_none()
                                    && continuation.is_none()
                                    && valid_cell;
                                for (kind, value, typed, valid_width, target) in &table_widths {
                                    table.width_type = kind.map(str::to_owned);
                                    table.width = *value;
                                    table.preferred_width.clone_from(typed);
                                    if valid_rows && *valid_width {
                                        let expected = expected_widths(*target);
                                        assert_recovered_widths(&table, &expected);
                                    } else {
                                        assert_eq!(recover_fixed_grid(&table), None, "{table:?}");
                                    }
                                }
                            }
                        }
                    }
                }
            }
        }
    }

    #[test]
    fn fixed_table_with_grid_preserves_original_widths_on_both_paths() {
        let mut table = gridless_rows(&[1500, 4500]);
        table.grid_widths = Some(vec![160.0, 240.0]);
        table.rows[0].cells.remove(1);
        table.rows[0].cells[0].col_span = Some(2.0);
        table.rows[0].cells[0].width_value = Some(6000.0);
        let measured = vec![
            vec![Some((10.0, 10.0, [10.0; 2]))],
            vec![Some((10.0, 10.0, [10.0; 2])); 2],
        ];
        assert_eq!(recover_fixed_grid(&table), None);
        assert_eq!(
            resolve_table_column_widths_with_content(&table, 624.0, Some(&measured)),
            vec![160.0, 240.0]
        );
        assert_eq!(resolve_table_column_widths(&table, 624.0), vec![312.0; 2]);
    }

    #[test]
    fn fixed_rows_keep_cell_widths_without_a_table_width() {
        let table = gridless_rows(&[2000, 3000, 4360]);
        let expected = [2000.0 / 15.0, 3000.0 / 15.0, 4360.0 / 15.0];
        assert_recovered_widths(&table, &expected);
    }

    #[test]
    fn fixed_auto_table_width_keeps_cell_widths_only_when_zero_or_absent() {
        let mut table = gridless_rows(&[1500, 4500]);
        table.width_type = Some("auto".into());
        for value in [None, Some(0.0)] {
            table.width = value;
            assert_recovered_widths(&table, &[100.0, 300.0]);
        }
        table.width = Some(9000.0);
        assert_eq!(recover_fixed_grid(&table), None);
        assert_eq!(resolve_table_column_widths(&table, 624.0), vec![300.0; 2]);
        let measured = vec![vec![Some((10.0, 10.0, [10.0; 2])); 2]; 2];
        assert_eq!(
            resolve_table_column_widths_with_content(&table, 600.0, Some(&measured)),
            vec![100.0, 300.0]
        );
    }

    #[test]
    fn flat_and_typed_auto_and_dxa_widths_conflict_in_either_order() {
        let mut table = gridless_rows(&[1500, 4500]);
        let conflicts = [("auto", 0.0, "dxa", 9000.0), ("dxa", 9000.0, "auto", 0.0)];
        for (flat, value, typed, preferred) in conflicts {
            table.width_type = Some(flat.into());
            table.width = Some(value);
            table.preferred_width = Some(crate::types::PreferredWidth {
                r#type: Some(typed.into()),
                value: Some(preferred),
            });
            assert_eq!(recover_fixed_grid(&table), None, "{table:?}");
        }
    }

    #[test]
    fn typed_and_flat_table_widths_must_agree_on_explicit_twips() {
        for (typed, flat, value) in [
            ("nil", "dxa", 9000.0),
            ("nil", "pct", 5000.0),
            ("auto", "dxa", 9000.0),
        ] {
            let mut table = fixed_table_without_grid(value, 1500.0, 4500.0);
            table.preferred_width = Some(crate::types::PreferredWidth {
                r#type: Some(typed.into()),
                value: None,
            });
            table.width_type = Some(flat.into());
            assert_eq!(recover_fixed_grid(&table), None, "{table:?}");
        }
        let mut table = fixed_table_without_grid(9000.0, 1500.0, 4500.0);
        table.preferred_width = Some(crate::types::PreferredWidth {
            r#type: Some("dxa".into()),
            value: Some(9000.0),
        });
        assert_eq!(recover_fixed_grid(&table), Some(vec![150.0, 450.0]));
        assert_recovered_widths(&table, &[150.0, 450.0]);
    }

    #[test]
    fn typed_table_width_is_validated_without_flat_fields() {
        let mut table = gridless_rows(&[1500, 4500]);
        for (kind, value, expected) in [
            ("dxa", Some(9000.0), Some([150.0, 450.0])),
            ("nil", None, Some([100.0, 300.0])),
            ("nil", Some(0.0), Some([100.0, 300.0])),
            ("nil", Some(9000.0), None),
            ("auto", Some(9000.0), None),
            ("pct", Some(5000.0), None),
            ("dxa", None, None),
            ("dxa", Some(0.0), None),
            ("dxa", Some(9000.5), None),
            ("dxa", Some(1_000_001.0), None),
        ] {
            table.preferred_width = Some(crate::types::PreferredWidth {
                r#type: Some(kind.into()),
                value,
            });
            let recovered = recover_fixed_grid(&table);
            assert_eq!(
                recovered.as_deref(),
                expected.as_ref().map(|w| w.as_slice())
            );
            if let Some(widths) = expected {
                assert_recovered_widths(&table, &widths);
            }
        }
    }

    #[test]
    fn repeated_spans_cannot_supply_individual_column_widths() {
        let mut table = gridless_rows(&[6000, 3000]);
        for row in &mut table.rows {
            row.cells[0].col_span = Some(2.0);
        }
        assert_eq!(recover_fixed_grid(&table), None);
    }

    fn fixed_table_without_grid(width: f64, left: f64, right: f64) -> TableBlock {
        serde_json::from_value(json!({
            "id": 0, "tableLayout": "fixed", "widthType": "dxa", "width": width,
            "rows": [{"id": 0, "cells": [
                {"id": 0, "blocks": [], "widthType": "dxa", "widthValue": left},
                {"id": 1, "blocks": [], "widthType": "dxa", "widthValue": right}
            ]}]
        }))
        .unwrap()
    }

    #[test]
    fn sub_twip_widths_keep_even_columns() {
        let table = fixed_table_without_grid(9000.0, 1e-305, 1e-305);
        let measured = vec![vec![Some((10.0, 10.0, [10.0; 2])); 2]];
        assert_eq!(recover_fixed_grid(&table), None);
        assert_eq!(resolve_table_column_widths(&table, 624.0), vec![300.0; 2]);
        assert_eq!(
            resolve_table_column_widths_with_content(&table, 624.0, Some(&measured)),
            vec![300.0; 2]
        );
    }

    #[test]
    fn oversized_or_inexact_spans_prevent_recovery() {
        for (left, right, merged) in [
            (3.0, 9_007_199_254_740_992.0, 9_007_199_254_740_996.0),
            (500_000.0, 500_001.0, 1_000_001.0),
            (1.0 + f64::EPSILON, 999_999.0, 1_000_000.0),
        ] {
            let mut table = fixed_table_without_grid(9000.0, left, right);
            let row = serde_json::from_value(json!({
                "id": 1, "cells": [{"id": 2, "blocks": [], "colSpan": 2,
                    "widthType": "dxa", "widthValue": merged}]
            }))
            .unwrap();
            table.rows.push(row);
            assert_eq!(recover_fixed_grid(&table), None);
            assert_eq!(resolve_table_column_widths(&table, 624.0), vec![300.0; 2]);
        }
    }

    #[test]
    fn conflicting_dxa_preferences_keep_even_columns() {
        let mut table = fixed_table_without_grid(6000.0, 1500.0, 4500.0);
        table.rows.push(table.rows[0].clone());
        for cell in &mut table.rows[0].cells {
            cell.preferred_width = Some(crate::types::PreferredWidth {
                r#type: Some("dxa".into()),
                value: Some(3000.0),
            });
        }
        let measured = vec![vec![Some((10.0, 10.0, [10.0; 2])); 2]; 2];
        assert_eq!(recover_fixed_grid(&table), None);
        assert_eq!(resolve_table_column_widths(&table, 600.0), vec![200.0; 2]);
        assert_eq!(
            resolve_table_column_widths_with_content(&table, 600.0, Some(&measured)),
            vec![200.0; 2]
        );
    }

    #[test]
    fn recovered_fixed_widths_scale_even_for_a_one_pixel_difference() {
        for (width, expected) in [(5985.0, [99.75, 299.25]), (6015.0, [100.25, 300.75])] {
            let table = fixed_table_without_grid(width, 1500.0, 4500.0);
            assert_recovered_widths(&table, &expected);
        }
    }

    #[test]
    fn vertical_merges_prevent_recovery_even_when_widths_agree() {
        let mut table = gridless_rows(&[1500, 4500]);
        table.rows[0].cells[1].row_span = Some(2.0);
        table.rows[1].cells[1].merge_continuation = Some(true);
        assert_eq!(recover_fixed_grid(&table), None);
        table.rows[1].cells.remove(1);
        assert_eq!(recover_fixed_grid(&table), None);
    }

    #[test]
    fn vertical_merge_fallback_preserves_widths_on_both_paths() {
        let mut table = fixed_table_without_grid(9000.0, 1500.0, 4500.0);
        table.rows[0].cells[0].row_span = Some(3.0);
        let mut row = table.rows[0].clone();
        row.cells.remove(0);
        table.rows.resize(3, row);
        let measured = vec![vec![Some((10.0, 10.0, [10.0; 2])); 2]; 3];
        for (content, expected) in [
            (None, [300.0, 300.0]),
            (Some(measured.as_slice()), [200.0, 400.0]),
        ] {
            let widths = resolve_table_column_widths_with_content(&table, 624.0, content);
            assert_eq!(widths, expected);
        }
    }

    #[test]
    fn recovers_one_twip_columns_across_many_full_row_spans() {
        const COLUMNS: usize = 16_384;
        let mut table: TableBlock = serde_json::from_value(json!({
            "id": 0, "tableLayout": "fixed",
            "rows": [
                {"id": 0, "cells": [
                    {"id": 0, "blocks": [], "widthType": "dxa", "widthValue": 1}
                ]},
                {"id": 1, "cells": [
                    {"id": 1, "blocks": [], "widthType": "dxa", "widthValue": COLUMNS,
                     "colSpan": COLUMNS}
                ]}
            ]
        }))
        .unwrap();
        let cell = table.rows[0].cells[0].clone();
        table.rows[0].cells.resize(COLUMNS, cell);
        let spanning_row = table.rows[1].clone();
        table.rows.resize(10_001, spanning_row);
        assert_eq!(recover_fixed_grid(&table), Some(vec![1.0 / 15.0; COLUMNS]));
    }

    #[test]
    fn empty_grid_preserves_fixed_width_precedence() {
        let table: TableBlock = serde_json::from_value(json!({
            "id": 0, "tableLayout": "fixed", "gridWidths": [], "columnWidths": [180, 90, 100],
            "rows": [
                {"id": 0, "gridAfter": 2, "cells": [
                    {"id": 0, "blocks": [], "widthType": "dxa", "widthValue": 1500}
                ]},
                {"id": 1, "cells": [
                    {"id": 1, "blocks": [], "widthType": "dxa", "widthValue": 1500},
                    {"id": 2, "blocks": [], "widthType": "dxa", "widthValue": 1500},
                    {"id": 3, "blocks": [], "widthType": "dxa", "widthValue": 1500}
                ]}
            ]
        }))
        .unwrap();
        let measured = vec![
            vec![Some((10.0, 10.0, [10.0; 2]))],
            vec![Some((10.0, 10.0, [10.0; 2])); 3],
        ];
        assert_eq!(
            resolve_content_fitted_column_widths(&table, 390.0, Some(&measured)),
            (vec![100.0, 130.0, 130.0], true)
        );
        assert_eq!(
            resolve_content_fitted_column_widths(&table, 390.0, None),
            (vec![180.0, 90.0, 100.0], false)
        );
    }

    #[test]
    fn recovered_fixed_columns_scale_proportionally_to_table_width() {
        let table: TableBlock = serde_json::from_value(json!({
            "id": 0, "tableLayout": "fixed", "widthType": "dxa", "width": 9000,
            "rows": [
                {"id": 0, "cells": [
                    {"id": 0, "blocks": [], "widthType": "dxa", "widthValue": 6000, "colSpan": 2}
                ]},
                {"id": 1, "cells": [
                    {"id": 1, "blocks": [], "widthType": "dxa", "widthValue": 1500},
                    {"id": 2, "blocks": [], "widthType": "dxa", "widthValue": 4500}
                ]}
            ]
        }))
        .unwrap();
        let measured = vec![
            vec![Some((10.0, 10.0, [10.0; 2]))],
            vec![Some((10.0, 10.0, [10.0; 2])); 2],
        ];
        assert_eq!(
            resolve_content_fitted_column_widths(&table, 624.0, Some(&measured)),
            (vec![150.0, 450.0], true)
        );
        assert_eq!(
            resolve_content_fitted_column_widths(&table, 624.0, None),
            (vec![150.0, 450.0], false)
        );
    }

    #[test]
    fn non_dxa_preferences_prevent_cell_width_recovery() {
        for kind in ["auto", "pct", "nil"] {
            let table: TableBlock = serde_json::from_value(json!({
                "id": 0, "tableLayout": "fixed",
                "rows": [{"id": 0, "cells": [
                    {"id": 0, "blocks": [], "widthType": "dxa", "widthValue": 1500,
                     "preferredWidth": {"type": kind, "value": 1500}},
                    {"id": 1, "blocks": [], "widthType": "dxa", "widthValue": 4500}
                ]}]
            }))
            .unwrap();
            assert_eq!(recover_fixed_grid(&table), None, "{kind}");
        }
    }

    #[test]
    fn missing_grid_uses_consistent_cell_widths_through_spans() {
        let cell = |id, width, span| json!({"id":id,"blocks":[],"widthType":"dxa","widthValue":width,"colSpan":span});
        for layout in ["fixed", "autofit"] {
            let mut table: TableBlock = serde_json::from_value(json!({
                "id":0,"tableLayout":layout,
                "rows":[
                    {"id":1,"cells":[cell(1,2220,1),cell(2,3180,2)]},
                    {"id":2,"cells":[cell(3,2220,1),cell(4,1080,1),cell(5,2100,1)]}
                ]
            }))
            .unwrap();
            if layout == "fixed" {
                assert_eq!(
                    resolve_table_column_widths(&table, 390.0),
                    vec![148.0, 72.0, 140.0]
                );
                let measured = vec![
                    vec![Some((10.0, 10.0, [10.0; 2])), Some((10.0, 10.0, [10.0; 2]))],
                    vec![
                        Some((10.0, 10.0, [10.0; 2])),
                        Some((10.0, 10.0, [10.0; 2])),
                        Some((10.0, 10.0, [10.0; 2])),
                    ],
                ];
                assert_eq!(
                    resolve_table_column_widths_with_content(&table, 390.0, Some(&measured)),
                    vec![148.0, 72.0, 140.0]
                );
            } else {
                assert_eq!(resolve_table_column_widths(&table, 390.0), vec![130.0; 3]);
            }
            table.rows[0].cells[1].width_value = Some(3000.0);
            assert_eq!(resolve_table_column_widths(&table, 390.0), vec![130.0; 3]);
            table.column_widths = Some(vec![180.0, 90.0, 100.0]);
            assert_eq!(
                resolve_table_column_widths(&table, 390.0),
                vec![180.0, 90.0, 100.0]
            );
        }
    }

    #[test]
    fn unknown_content_uses_main_algorithm_before_docx_layout() {
        for (algorithm, layout, expected) in [
            (None, None, 300.0),
            (None, Some("fixed"), 300.0),
            (None, Some("autofit"), 100.0),
            (Some("legacy"), Some("autofit"), 300.0),
            (Some("fixed"), Some("autofit"), 300.0),
            (Some("autofit"), Some("fixed"), 100.0),
        ] {
            for table_layout in ["fixed", "autofit"] {
                let block: TableBlock = serde_json::from_value(json!({
                    "id": 0, "widthAlgorithm": algorithm, "layoutMode": layout,
                    "tableLayout": table_layout, "columnWidths": [300],
                    "rows": [{"id": 0, "cells": [
                        {"id": 0, "blocks": [], "widthValue": 1500, "widthType": "dxa"}
                    ]}]
                }))
                .unwrap();
                for content in [None, Some(vec![vec![None]])] {
                    assert_eq!(
                        resolve_content_fitted_column_widths(&block, 600.0, content.as_deref()),
                        (vec![expected], false)
                    );
                }
            }
        }
    }

    #[test]
    fn docx_layout_sizes_known_content_and_preserves_explicit_algorithm_overrides() {
        for layout in ["fixed", "autofit"] {
            let mut block: TableBlock = serde_json::from_value(json!({
                "id": 0, "tableLayout": layout, "columnWidths": [300],
                "rows": [{"id": 0, "cells": [
                    {"id": 0, "blocks": [], "widthValue": 1500, "widthType": "dxa"}
                ]}]
            }))
            .unwrap();
            let content = vec![vec![Some((20.0, 30.0, [20.0; 2]))]];
            assert_eq!(
                resolve_content_fitted_column_widths(&block, 600.0, Some(&content)),
                (vec![100.0], true)
            );
            block.width_algorithm = Some("legacy".to_owned());
            assert_eq!(
                resolve_content_fitted_column_widths(&block, 600.0, Some(&content)),
                (vec![300.0], false)
            );
        }
    }

    #[test]
    fn fixed_layout_replaces_first_row_grid_widths_before_reducing_the_total() {
        for (table_width, expected) in [
            (9000.0, [100.0, 500.0]),
            (6000.0, [200.0 / 3.0, 1000.0 / 3.0]),
        ] {
            let mut block: TableBlock = serde_json::from_value(json!({
                "id": 0, "layoutMode": "fixed",
                "gridWidths": [twips_to_pixels(4500.0), twips_to_pixels(4500.0)],
                "preferredWidth": {"value": table_width, "type": "dxa"},
                "rows": [
                    {"id": 0, "cells": [
                        {"id": 0, "blocks": [], "minContentWidth": 0, "maxContentWidth": 0, "preferredWidth": {"value": 1500, "type": "dxa"}},
                        {"id": 1, "blocks": [], "minContentWidth": 0, "maxContentWidth": 0, "preferredWidth": {"value": 7500, "type": "dxa"}}
                    ]},
                    {"id": 1, "cells": [
                        {"id": 2, "blocks": [], "minContentWidth": 0, "maxContentWidth": 0, "widthValue": 7500, "widthType": "dxa"},
                        {"id": 3, "blocks": [], "minContentWidth": 0, "maxContentWidth": 0, "widthValue": 1500, "widthType": "dxa"}
                    ]}
                ]
            }))
            .unwrap();
            for legacy in [false, true] {
                if legacy {
                    for cell in &mut block.rows[0].cells {
                        let preferred = cell.preferred_width.take().unwrap();
                        cell.width_value = preferred.value;
                        cell.width_type = preferred.r#type;
                    }
                }
                let widths = resolve_table_column_widths(&block, 601.333_333);
                for (actual, expected) in widths.iter().zip(expected) {
                    assert_close_to(*actual, expected, 6);
                }
            }
        }
    }

    #[test]
    fn fixed_layout_enlarges_automatic_columns_in_proportion_to_the_grid() {
        let mut block: TableBlock = serde_json::from_value(json!({
            "id": 0, "layoutMode": "fixed",
            "gridWidths": [twips_to_pixels(1500.0), twips_to_pixels(4500.0)],
            "preferredWidth": {"value": 9000, "type": "dxa"},
            "rows": [{"id": 0, "cells": [
                {"id": 0, "blocks": [], "minContentWidth": 0, "maxContentWidth": 0, "preferredWidth": {"value": 0, "type": "auto"}},
                {"id": 1, "blocks": [], "minContentWidth": 0, "maxContentWidth": 0, "preferredWidth": {"value": 0, "type": "auto"}}
            ]}]
        }))
        .unwrap();
        for legacy in [false, true] {
            if legacy {
                for cell in &mut block.rows[0].cells {
                    let preferred = cell.preferred_width.take().unwrap();
                    cell.width_value = preferred.value;
                    cell.width_type = preferred.r#type;
                }
            }
            assert_eq!(
                resolve_table_column_widths(&block, 601.333_333),
                vec![150.0, 450.0]
            );
        }
    }

    #[test]
    fn fixed_layout_replaces_spanning_first_row_preferences() {
        let block: TableBlock = serde_json::from_value(json!({
            "id": 0, "layoutMode": "fixed", "gridWidths": [300, 300, 300],
            "preferredWidth": {"value": 9000, "type": "dxa"},
            "rows": [{"id": 0, "cells": [
                {"id": 0, "blocks": [], "minContentWidth": 0, "maxContentWidth": 0, "colSpan": 2,
                 "preferredWidth": {"value": 1500, "type": "dxa"}},
                {"id": 1, "blocks": [], "minContentWidth": 0, "maxContentWidth": 0, "preferredWidth": {"value": 7500, "type": "dxa"}}
            ]}]
        }))
        .unwrap();
        assert_eq!(
            resolve_table_column_widths(&block, 600.0),
            vec![50.0, 50.0, 500.0]
        );
    }

    #[test]
    fn autofit_uses_intrinsic_min_and_max_widths_and_shrinks_to_content() {
        let block: TableBlock = serde_json::from_value(json!({
            "id": 0,
            "rows": [{ "id": 0, "cells": [
                { "id": 0, "blocks": [], "minContentWidth": 50, "maxContentWidth": 150 },
                { "id": 1, "blocks": [], "minContentWidth": 100, "maxContentWidth": 200 }
            ] }],
            "gridWidths": [300, 300],
            "layoutMode": "autofit",
        }))
        .unwrap();
        assert_eq!(
            resolve_table_column_widths(&block, 600.0),
            vec![150.0, 200.0]
        );
    }

    #[test]
    fn autofit_unknown_widths_use_main_metadata_and_report_unfitted() {
        let content = vec![vec![None], vec![Some((3.5547, 3.5547, [3.5547; 2]))]];
        for (preferred, expected) in [
            (json!({"value": 2500, "type": "pct"}), 300.0),
            (json!({"value": 1500, "type": "dxa"}), 100.0),
            (json!({"value": 4500, "type": "auto"}), 300.0),
        ] {
            let mut block: TableBlock = serde_json::from_value(json!({
                "id": 0, "layoutMode": "autofit", "gridWidths": [100],
                "rows": [
                    {"id": 0, "cells": [{"id": 0, "blocks": [], "preferredWidth": preferred}]},
                    {"id": 1, "cells": [plain_cell()]}
                ]
            }))
            .unwrap();
            assert_eq!(
                resolve_content_fitted_column_widths(&block, 600.0, Some(&content)),
                (vec![expected], false)
            );
            block.width = Some(9000.0);
            block.width_type = Some("auto".to_owned());
            assert_eq!(
                resolve_content_fitted_column_widths(&block, 600.0, Some(&content)),
                (vec![600.0], false)
            );
        }
    }

    #[test]
    fn autofit_whose_indent_leaves_too_little_room_keeps_its_grid() {
        for (indent, grid) in [
            (600.0, json!({"columnWidths": [100, 100]})),
            (599.0, json!({"columnWidths": [100, 100]})),
            (600.0, json!({"gridWidths": [100, 100]})),
            (599.0, json!({"gridWidths": [100, 100]})),
        ] {
            let mut table = json!({
                "id": 0,
                "rows": [{ "id": 0, "cells": [
                    { "id": 0, "blocks": [], "minContentWidth": 40, "maxContentWidth": 40 },
                    { "id": 1, "blocks": [], "minContentWidth": 40, "maxContentWidth": 40 }
                ] }],
                "indent": indent,
                "layoutMode": "autofit",
            });
            table
                .as_object_mut()
                .unwrap()
                .extend(grid.as_object().unwrap().clone());
            let block: TableBlock = serde_json::from_value(table).unwrap();
            assert_eq!(
                resolve_table_column_widths(&block, 600.0),
                vec![100.0, 100.0],
                "{indent}"
            );
        }
    }

    #[test]
    fn autofit_with_zero_padding_and_exhausted_indent_keeps_its_grid() {
        for grid in [
            json!({"columnWidths": [100, 100]}),
            json!({"gridWidths": [100, 100]}),
        ] {
            let mut table = json!({
                "id": 0, "layoutMode": "autofit", "indent": 600,
                "rows": [{"id": 0, "cells": [
                    {"id": 0, "blocks": [], "minContentWidth": 40, "maxContentWidth": 40,
                     "padding": {"top": 0, "bottom": 0, "left": 0, "right": 0}},
                    {"id": 1, "blocks": [], "minContentWidth": 40, "maxContentWidth": 40,
                     "padding": {"top": 0, "bottom": 0, "left": 0, "right": 0}}
                ]}]
            });
            table
                .as_object_mut()
                .unwrap()
                .extend(grid.as_object().unwrap().clone());
            let block: TableBlock = serde_json::from_value(table).unwrap();
            assert_eq!(
                resolve_table_column_widths(&block, 600.0),
                vec![100.0, 100.0]
            );
        }
    }

    #[test]
    fn autofit_keeps_its_grid_when_each_column_would_shrink_below_its_minimum() {
        let mut block: TableBlock = serde_json::from_value(json!({
            "id": 0, "layoutMode": "autofit", "gridWidths": [100, 100], "indent": 500,
            "rows": [{"id": 0, "cells": [
                {"id": 0, "blocks": [], "minContentWidth": 300, "maxContentWidth": 300},
                {"id": 1, "blocks": [], "minContentWidth": 300, "maxContentWidth": 300}
            ]}]
        }))
        .unwrap();
        assert_eq!(
            resolve_table_column_widths(&block, 600.0),
            vec![100.0, 100.0]
        );
        block.indent = Some(570.0);
        assert_eq!(
            resolve_table_column_widths(&block, 600.0),
            vec![100.0, 100.0]
        );
        block.indent = Some(571.0);
        assert_eq!(
            resolve_table_column_widths(&block, 600.0),
            vec![100.0, 100.0]
        );
        block.indent = Some(19.0);
        assert_eq!(
            resolve_table_column_widths(&block, 20.0),
            vec![100.0, 100.0]
        );
    }

    #[test]
    fn autofit_keeps_its_grid_with_known_minimums_and_varying_padding() {
        let mut block: TableBlock = serde_json::from_value(json!({
            "id": 0, "layoutMode": "autofit", "gridWidths": [100, 100], "indent": 500,
            "rows": [
                {"id": 0, "cells": [
                    {"id": 0, "blocks": [], "minContentWidth": 300, "maxContentWidth": 300,
                     "padding": {"top": 0, "bottom": 0, "left": 40, "right": 20}},
                    {"id": 1, "blocks": [], "minContentWidth": 300, "maxContentWidth": 300,
                     "padding": {"top": 0, "bottom": 0, "left": 0, "right": 0}}
                ]},
                {"id": 1, "cells": [
                    {"id": 2, "blocks": [], "minContentWidth": 300, "maxContentWidth": 300,
                     "padding": {"top": 0, "bottom": 0, "left": 0, "right": 0}},
                    {"id": 3, "blocks": [], "minContentWidth": 300, "maxContentWidth": 300,
                     "padding": {"top": 0, "bottom": 0, "left": 30, "right": 30}}
                ]}
            ]
        }))
        .unwrap();
        assert_eq!(
            resolve_table_column_widths(&block, 600.0),
            vec![100.0, 100.0]
        );
        let padding = block.rows[1].cells[1].padding.as_mut().unwrap();
        padding.left = 20.0;
        padding.right = 20.0;
        assert_eq!(
            resolve_table_column_widths(&block, 600.0),
            vec![100.0, 100.0]
        );
        let padding = block.rows[0].cells[0].padding.as_mut().unwrap();
        padding.left = 29.0;
        assert_eq!(
            resolve_table_column_widths(&block, 600.0),
            vec![100.0, 100.0]
        );
        block.indent = Some(599.0);
        for row in &mut block.rows {
            for cell in &mut row.cells {
                let padding = cell.padding.as_mut().unwrap();
                padding.left = 0.0;
                padding.right = 0.0;
            }
        }
        assert_eq!(
            resolve_table_column_widths(&block, 600.0),
            vec![100.0, 100.0]
        );
        block.indent = Some(598.0);
        assert_eq!(
            resolve_table_column_widths(&block, 600.0),
            vec![100.0, 100.0]
        );
    }

    #[test]
    fn autofit_keeps_its_grid_when_shrinking_would_crop_an_inline_image() {
        let block: TableBlock = serde_json::from_value(json!({
            "id": 0, "layoutMode": "autofit", "gridWidths": [200, 400],
            "preferredWidth": {"value": 9000, "type": "dxa"},
            "rows": [{"id": 0, "cells": [
                {"id": 0, "minContentWidth": 200, "maxContentWidth": 200,
                 "blocks": [{"kind": "paragraph", "id": 0, "runs": [
                     {"kind": "image", "src": "", "width": 200, "height": 40}
                 ]}],
                 "preferredWidth": {"value": 0, "type": "auto"},
                 "padding": {"top": 0, "bottom": 0, "left": 0, "right": 0}},
                {"id": 1, "blocks": [], "minContentWidth": 1510.16, "maxContentWidth": 1510.16,
                 "preferredWidth": {"value": 0, "type": "auto"},
                 "padding": {"top": 0, "bottom": 0, "left": 0, "right": 0}}
            ]}]
        }))
        .unwrap();
        assert_eq!(
            resolve_table_column_widths(&block, 600.0),
            vec![200.0, 400.0]
        );
    }

    #[test]
    fn autofit_keeps_its_grid_when_shrinking_would_crop_an_indented_image_or_nested_table() {
        let image = json!({"kind": "paragraph", "id": 0,
            "attrs": {"indent": {"left": 100}},
            "runs": [{"kind": "image", "src": "", "width": 200, "height": 40}]});
        let nested = json!({"kind": "table", "id": 1, "layoutMode": "fixed", "columnWidths": [200],
        "rows": [{"id": 0, "cells": [{"id": 0, "blocks": [
            {"kind": "paragraph", "id": 2, "runs": [
                {"kind": "image", "src": "", "width": 200, "height": 40}
            ]}
        ]}]}]});
        let sibling = json!([{"kind": "paragraph", "id": 3, "runs": [
            {"kind": "image", "src": "", "width": 1, "height": 1}
        ]}]);
        for (grid, content, minimum, other, other_blocks) in [
            ([300.0, 300.0], image.clone(), 300.0, 498.35, json!([])),
            ([200.0, 400.0], nested, 200.0, 1510.16, json!([])),
            ([300.0, 300.0], image, 300.0, 498.35, sibling),
        ] {
            let block: TableBlock = serde_json::from_value(json!({
                "id": 0, "layoutMode": "autofit", "gridWidths": grid,
                "preferredWidth": {"value": 9000, "type": "dxa"},
                "rows": [{"id": 0, "cells": [
                    {"id": 0, "blocks": [content],
                     "minContentWidth": minimum, "maxContentWidth": minimum,
                     "preferredWidth": {"value": 0, "type": "auto"},
                     "padding": {"top": 0, "bottom": 0, "left": 0, "right": 0}},
                    {"id": 1, "blocks": other_blocks,
                     "minContentWidth": other, "maxContentWidth": other,
                     "preferredWidth": {"value": 0, "type": "auto"},
                     "padding": {"top": 0, "bottom": 0, "left": 0, "right": 0}}
                ]}]
            }))
            .unwrap();
            assert_eq!(resolve_table_column_widths(&block, 600.0), grid.to_vec());
        }
    }

    #[test]
    fn autofit_unmeasured_images_use_main_preferred_widths() {
        for (indent, preferred, expected) in [(0, 1500, 100.0), (100, 3750, 250.0)] {
            let block: TableBlock = serde_json::from_value(json!({
                "id": 0, "layoutMode": "autofit", "gridWidths": [300, 300],
                "rows": [{"id": 0, "cells": [
                    {"id": 0, "blocks": [{"kind": "paragraph", "id": 0,
                        "attrs": {"indent": {"left": indent}},
                        "runs": [
                            {"kind": "image", "src": "", "width": 200, "height": 40},
                            {"kind": "text", "text": "x"}
                        ]}],
                     "preferredWidth": {"value": preferred, "type": "dxa"},
                     "padding": {"top": 0, "bottom": 0, "left": 0, "right": 0}},
                    {"id": 1, "blocks": [],
                     "preferredWidth": {"value": 0, "type": "auto"},
                     "padding": {"top": 0, "bottom": 0, "left": 0, "right": 0}}
                ]}]
            }))
            .unwrap();
            assert_eq!(
                resolve_table_column_widths(&block, 600.0),
                vec![expected, 300.0],
                "indent {indent}"
            );
        }
    }

    #[test]
    fn autofit_keeps_its_grid_when_shrinking_would_clip_known_text_minimums() {
        let block: TableBlock = serde_json::from_value(json!({
            "id": 0, "layoutMode": "autofit", "gridWidths": [300, 300],
            "preferredWidth": {"value": 9000, "type": "dxa"},
            "rows": [{"id": 0, "cells": [
                {"id": 0, "blocks": [{"kind": "paragraph", "id": 0, "runs": [
                    {"kind": "text", "text": "W"}
                ]}],
                 "preferredWidth": {"value": 0, "type": "auto"},
                 "padding": {"top": 0, "bottom": 0, "left": 0, "right": 0}},
                {"id": 1, "blocks": [{"kind": "paragraph", "id": 1, "runs": [
                    {"kind": "text", "text": "W".repeat(100)}
                ]}],
                 "preferredWidth": {"value": 0, "type": "auto"},
                 "padding": {"top": 0, "bottom": 0, "left": 0, "right": 0}}
            ]}]
        }))
        .unwrap();
        let content = vec![vec![
            Some((15.1016, 15.1016, [15.1016; 2])),
            Some((1510.16, 1510.16, [1510.16; 2])),
        ]];
        assert_eq!(
            resolve_table_column_widths_with_content(&block, 600.0, Some(&content)),
            vec![300.0, 300.0]
        );
    }

    #[test]
    fn autofit_nested_tables_keep_the_outer_grid_and_main_child_width() {
        use crate::measure_blocks::{MeasurementConfig, measure_block};
        use crate::types::{BlockExtent, LayoutBlock};

        let child = json!({"kind": "table", "id": 1, "layoutMode": "autofit", "gridWidths": [300],
            "preferredWidth": {"value": 0, "type": "auto"},
            "rows": [{"id": 1, "cells": [
                {"id": 1, "preferredWidth": {"value": 1500, "type": "dxa"},
                 "padding": {"top": 0, "bottom": 0, "left": 0, "right": 0},
                 "blocks": [{"kind": "paragraph", "id": 0, "runs": [
                     {"kind": "image", "src": "", "width": 200, "height": 40},
                     {"kind": "text", "text": "x"}
                 ]}]}
            ]}]
        });
        let mut outer: LayoutBlock = serde_json::from_value(json!({
            "kind": "table", "id": 0, "layoutMode": "autofit", "gridWidths": [300],
            "preferredWidth": {"value": 0, "type": "auto"},
            "rows": [{"id": 0, "cells": [
                {"id": 0, "padding": {"top": 0, "bottom": 0, "left": 0, "right": 0},
                 "blocks": [child]}
            ]}]
        }))
        .unwrap();
        let LayoutBlock::Table(table) = &outer else {
            panic!()
        };
        let LayoutBlock::Table(child) = &table.rows[0].cells[0].blocks[0] else {
            panic!()
        };
        let LayoutBlock::Paragraph(paragraph) = &child.rows[0].cells[0].blocks[0] else {
            panic!()
        };
        let config = MeasurementConfig {
            defaults: json!({"fontFamily": "Arial", "fontSize": 12}),
            ..MeasurementConfig::default()
        };
        let content = vec![vec![
            crate::typed_measure::intrinsic_widths(paragraph, 600.0, &config)
                .map(|(minimum, maximum)| (minimum, maximum, [minimum; 2])),
        ]];
        assert_eq!(content, vec![vec![None]]);
        assert_eq!(
            resolve_table_column_widths_with_content(child, 600.0, Some(&content)),
            vec![100.0]
        );
        let BlockExtent::Table(measured) = measure_block(&mut outer, 600.0, &config).unwrap()
        else {
            panic!()
        };
        assert_eq!(measured.column_widths, vec![300.0]);
        let cell = &measured.rows[0].cells[0];
        assert_eq!(cell.width, 300.0);
        let BlockExtent::Table(child) = &cell.blocks[0] else {
            panic!()
        };
        assert_eq!(child.column_widths.iter().sum::<f64>(), 100.0);
        assert!(child.column_widths.iter().sum::<f64>() <= cell.width);
    }

    #[test]
    fn autofit_keeps_its_grid_when_shrinking_would_hide_another_cells_text() {
        for padding in [
            Value::Null,
            json!({"top": 0, "bottom": 0, "left": 7, "right": 7}),
        ] {
            let block: TableBlock = serde_json::from_value(json!({
                "id": 0, "layoutMode": "autofit", "gridWidths": [300, 300],
                "preferredWidth": {"value": 9000, "type": "dxa"},
                "rows": [{"id": 0, "cells": [
                    {"id": 0, "blocks": [], "minContentWidth": 4000, "maxContentWidth": 4000,
                     "preferredWidth": {"value": 0, "type": "auto"}, "padding": padding},
                    {"id": 1, "blocks": [], "minContentWidth": 49, "maxContentWidth": 49,
                     "preferredWidth": {"value": 0, "type": "auto"}, "padding": padding}
                ]}]
            }))
            .unwrap();
            assert_eq!(
                resolve_table_column_widths(&block, 600.0),
                vec![300.0, 300.0]
            );
        }
    }

    #[test]
    fn autofit_keeps_its_grid_when_shrinking_below_merged_cell_minimums() {
        for merged_first in [true, false] {
            let merged = json!({"id": 0, "cells": [
                {"id": 0, "blocks": [], "colSpan": 2,
                 "minContentWidth": 40, "maxContentWidth": 40,
                 "preferredWidth": {"value": 0, "type": "auto"},
                 "padding": {"top": 0, "bottom": 0, "left": 7, "right": 7}}
            ]});
            let individual = json!({"id": 1, "cells": [
                {"id": 1, "blocks": [], "minContentWidth": 20, "maxContentWidth": 20,
                 "preferredWidth": {"value": 0, "type": "auto"},
                 "padding": {"top": 0, "bottom": 0, "left": 0, "right": 0}},
                {"id": 2, "blocks": [], "minContentWidth": 1180, "maxContentWidth": 1180,
                 "preferredWidth": {"value": 0, "type": "auto"},
                 "padding": {"top": 0, "bottom": 0, "left": 0, "right": 0}}
            ]});
            let rows = if merged_first {
                vec![merged, individual]
            } else {
                vec![individual, merged]
            };
            let block: TableBlock = serde_json::from_value(json!({
                "id": 0, "layoutMode": "autofit", "gridWidths": [300, 300], "rows": rows
            }))
            .unwrap();
            assert_eq!(
                resolve_table_column_widths(&block, 600.0),
                vec![300.0, 300.0]
            );
        }
    }

    #[test]
    fn table_width_budget_matches_placement_alignment() {
        for justification in [
            None,
            Some("left"),
            Some("start"),
            Some("end"),
            Some("center"),
            Some("right"),
        ] {
            for bidi in [false, true] {
                let mut block: TableBlock = serde_json::from_value(json!({
                    "id": 0, "layoutMode": "autofit", "gridWidths": [300, 300],
                    "preferredWidth": {"value": 5000, "type": "pct"},
                    "indent": 100, "justification": justification, "bidi": bidi,
                    "rows": [{"id": 0, "cells": [
                        {"id": 0, "blocks": [], "minContentWidth": 40, "maxContentWidth": 40},
                        {"id": 1, "blocks": [], "minContentWidth": 40, "maxContentWidth": 40}
                    ]}]
                }))
                .unwrap();
                let indent = if matches!(justification, Some("center" | "right")) {
                    0.0
                } else {
                    100.0
                };
                for legacy in [false, true] {
                    if legacy {
                        let preferred = block.preferred_width.take().unwrap();
                        block.width = preferred.value;
                        block.width_type = preferred.r#type;
                    }
                    assert_eq!(
                        resolve_table_column_widths(&block, 600.0),
                        vec![(600.0 - indent) / 2.0; 2],
                        "{justification:?}, bidi={bidi}, legacy={legacy}"
                    );
                }
            }
        }
    }

    #[test]
    fn autofit_cell_percentages_use_the_content_sized_table_width() {
        let mut block: TableBlock = serde_json::from_value(json!({
            "id": 0, "layoutMode": "autofit", "gridWidths": [300, 300],
            "rows": [{"id": 0, "cells": [
                {"id": 0, "preferredWidth": {"value": 2500, "type": "pct"},
                 "blocks": [{"kind": "paragraph", "id": 0, "runs": [{"kind": "text", "text": "Hello"}]}]},
                {"id": 1, "preferredWidth": {"value": 2500, "type": "pct"},
                 "blocks": [{"kind": "paragraph", "id": 1, "runs": [{"kind": "text", "text": "Hello"}]}]}
            ]}]
        }))
        .unwrap();
        let content = vec![vec![
            Some((36.0, 36.0, [36.0; 2])),
            Some((36.0, 36.0, [36.0; 2])),
        ]];
        for legacy in [false, true] {
            if legacy {
                for cell in &mut block.rows[0].cells {
                    let preferred = cell.preferred_width.take().unwrap();
                    cell.width_value = preferred.value;
                    cell.width_type = preferred.r#type;
                }
            }
            let widths =
                resolve_table_column_widths_with_content(&block, 601.333_333, Some(&content));
            for width in widths {
                assert_close_to(width, 36.0, 6);
            }
        }
        block.width = Some(9000.0);
        block.width_type = Some("dxa".to_owned());
        assert_eq!(
            resolve_table_column_widths_with_content(&block, 601.333_333, Some(&content)),
            vec![300.0, 300.0]
        );
    }

    #[test]
    fn autofit_percentages_balance_unequal_content_and_unpriced_columns() {
        for (first, second, expected) in [
            (Some(2500), Some(2500), [72.0, 72.0]),
            (Some(2500), None, [72.0, 72.0]),
            (Some(1250), Some(3750), [36.0, 108.0]),
            (Some(3750), None, [216.0, 72.0]),
        ] {
            let block: TableBlock = serde_json::from_value(json!({
                "id": 0, "layoutMode": "autofit", "gridWidths": [300, 300],
                "rows": [{"id": 0, "cells": [
                    {"id": 0, "blocks": [], "widthValue": first, "widthType": "pct",
                     "minContentWidth": 36, "maxContentWidth": 36},
                    {"id": 1, "blocks": [], "widthValue": second, "widthType": "pct",
                     "minContentWidth": 72, "maxContentWidth": 72}
                ]}]
            }))
            .unwrap();
            let widths = resolve_table_column_widths(&block, 601.333_333);
            for (actual, expected) in widths.iter().zip(expected) {
                assert_close_to(*actual, expected, 6);
            }
        }
    }

    #[test]
    fn autofit_preserves_content_sized_width_when_all_percentages_total_less_than_100() {
        let mut block: TableBlock = serde_json::from_value(json!({
            "id": 0, "layoutMode": "autofit", "gridWidths": [300, 300],
            "rows": [{"id": 0, "cells": [
                {"id": 0, "preferredWidth": {"value": 1250, "type": "pct"},
                 "blocks": [{"kind": "paragraph", "id": 0, "runs": [{"kind": "text", "text": "Hello"}]}]},
                {"id": 1, "preferredWidth": {"value": 1250, "type": "pct"},
                 "blocks": [{"kind": "paragraph", "id": 1, "runs": [{"kind": "text", "text": "HelloHello"}]}]}
            ]}]
        }))
        .unwrap();
        let content = vec![vec![
            Some((36.4675, 36.4675, [36.4675; 2])),
            Some((72.935, 72.935, [72.935; 2])),
        ]];
        for legacy in [false, true] {
            if legacy {
                for cell in &mut block.rows[0].cells {
                    let preferred = cell.preferred_width.take().unwrap();
                    cell.width_value = preferred.value;
                    cell.width_type = preferred.r#type;
                }
            }
            let widths =
                resolve_table_column_widths_with_content(&block, 601.333_333, Some(&content));
            assert_eq!(widths.len(), 2);
            for width in widths {
                assert_close_to(width, 145.87, 6);
            }
        }
    }

    #[test]
    fn autofit_preserves_unequal_ratios_when_all_percentages_total_less_than_100() {
        let mut block: TableBlock = serde_json::from_value(json!({
            "id": 0, "layoutMode": "autofit", "gridWidths": [300, 300],
            "rows": [{"id": 0, "cells": [
                {"id": 0, "preferredWidth": {"value": 1250, "type": "pct"},
                 "blocks": [{"kind": "paragraph", "id": 0, "runs": [{"kind": "text", "text": "Hello"}]}]},
                {"id": 1, "preferredWidth": {"value": 2500, "type": "pct"},
                 "blocks": [{"kind": "paragraph", "id": 1, "runs": [{"kind": "text", "text": "HelloHello"}]}]}
            ]}]
        }))
        .unwrap();
        let content = vec![vec![
            Some((36.4675, 36.4675, [36.4675; 2])),
            Some((72.935, 72.935, [72.935; 2])),
        ]];
        for legacy in [false, true] {
            if legacy {
                for cell in &mut block.rows[0].cells {
                    let preferred = cell.preferred_width.take().unwrap();
                    cell.width_value = preferred.value;
                    cell.width_type = preferred.r#type;
                }
            }
            let widths =
                resolve_table_column_widths_with_content(&block, 601.333_333, Some(&content));
            assert_eq!(widths.len(), 2);
            for (actual, expected) in widths.iter().zip([48.60, 97.27]) {
                assert_close_to(*actual, expected, 1);
            }
            assert_close_to(widths[1] / widths[0], 2.0, 6);
            assert_close_to(widths.iter().sum(), 145.87, 6);
        }
    }

    #[test]
    fn autofit_automatic_cell_widths_ignore_numeric_and_pixel_preferences() {
        let mut block: TableBlock = serde_json::from_value(json!({
            "id": 0, "layoutMode": "autofit", "gridWidths": [300, 300],
            "width": 9000, "widthType": "auto",
            "rows": [{"id": 0, "cells": [
                {"id": 0, "width": 300, "preferredWidth": {"value": 4500, "type": "auto"},
                 "minContentWidth": 36, "maxContentWidth": 36,
                 "blocks": [{"kind": "paragraph", "id": 0, "runs": [{"kind": "text", "text": "Hello"}]}]},
                {"id": 1, "width": 300, "preferredWidth": {"value": 4500, "type": "auto"},
                 "minContentWidth": 36, "maxContentWidth": 36,
                 "blocks": [{"kind": "paragraph", "id": 1, "runs": [{"kind": "text", "text": "Hello"}]}]}
            ]}]
        }))
        .unwrap();
        for legacy in [false, true] {
            if legacy {
                for cell in &mut block.rows[0].cells {
                    let preferred = cell.preferred_width.take().unwrap();
                    cell.width_value = preferred.value;
                    cell.width_type = preferred.r#type;
                }
            }
            let widths = resolve_table_column_widths(&block, 601.333_333);
            for width in widths {
                assert_close_to(width, 36.0, 6);
            }
        }
    }

    #[test]
    fn fixed_layout_scales_oversubscribed_grids_and_preferences_to_table_width() {
        for (grid, preferred, expected) in [
            ([300.0, 300.0], [200.0, 200.0], [200.0, 200.0]),
            ([100.0, 100.0], [450.0, 150.0], [300.0, 100.0]),
        ] {
            let block: TableBlock = serde_json::from_value(json!({
                "id": 0, "layoutMode": "fixed", "gridWidths": grid,
                "preferredWidth": {"value": 6000, "type": "dxa"},
                "rows": [{"id": 0, "cells": [
                    {"id": 0, "blocks": [], "minContentWidth": 0, "maxContentWidth": 0, "width": preferred[0]},
                    {"id": 1, "blocks": [], "minContentWidth": 0, "maxContentWidth": 0, "width": preferred[1]}
                ]}]
            }))
            .unwrap();
            let widths = resolve_table_column_widths(&block, 600.0);
            for (actual, expected) in widths.iter().zip(expected) {
                assert_close_to(*actual, expected, 6);
            }
        }
    }

    #[test]
    fn autofit_grid_fallback_preserves_unbreakable_minimums_and_explicit_table_widths() {
        let block: TableBlock = serde_json::from_value(json!({
            "id": 0, "layoutMode": "autofit", "gridWidths": [600],
            "rows": [{"id": 0, "cells": [
                {"id": 0, "blocks": [], "minContentWidth": 1510.16, "maxContentWidth": 1510.16}
            ]}]
        }))
        .unwrap();
        assert_close_to(resolve_table_column_widths(&block, 600.0)[0], 600.0, 6);
        assert_eq!(resolve_table_column_widths(&block, 0.0), vec![600.0]);

        let mut block: TableBlock = serde_json::from_value(json!({
            "id": 0, "layoutMode": "autofit", "gridWidths": [300, 300],
            "preferredWidth": {"value": 15000, "type": "dxa"},
            "rows": [{"id": 0, "cells": [
                {"id": 0, "blocks": [], "minContentWidth": 900, "maxContentWidth": 1000},
                {"id": 1, "blocks": [], "minContentWidth": 300, "maxContentWidth": 500}
            ]}]
        }))
        .unwrap();
        assert_eq!(
            resolve_table_column_widths(&block, 600.0),
            vec![500.0, 500.0]
        );
        block.indent = Some(60.0);
        assert_eq!(
            resolve_table_column_widths(&block, 600.0),
            vec![500.0, 500.0]
        );
    }

    #[test]
    fn autofit_grid_fallback_preserves_percentage_table_width_with_indent() {
        let mut block: TableBlock = serde_json::from_value(json!({
            "id": 0, "layoutMode": "autofit", "gridWidths": [300, 300], "indent": 60,
            "preferredWidth": {"value": 10000, "type": "pct"},
            "rows": [{"id": 0, "cells": [
                {"id": 0, "blocks": [], "minContentWidth": 900, "maxContentWidth": 1000},
                {"id": 1, "blocks": [], "minContentWidth": 300, "maxContentWidth": 500}
            ]}]
        }))
        .unwrap();
        for legacy in [false, true] {
            if legacy {
                let preferred = block.preferred_width.take().unwrap();
                block.width = preferred.value;
                block.width_type = preferred.r#type;
            }
            assert_eq!(
                resolve_table_column_widths(&block, 600.0),
                vec![600.0, 600.0]
            );
        }
    }

    fn autofit_table_with_width(value: f64, width_type: &str, indent: f64) -> TableBlock {
        serde_json::from_value(json!({
            "id": 0, "tableLayout": "autofit", "indent": indent,
            "preferredWidth": {"value": value, "type": width_type},
            "gridWidths": [450, 450], "columnWidths": [450, 450],
            "rows": [{"id": 0, "cells": [
                {"id": 0, "blocks": [], "preferredWidth": {"value": 6750, "type": "dxa"}},
                {"id": 1, "blocks": [], "preferredWidth": {"value": 6750, "type": "dxa"}}
            ]}]
        }))
        .unwrap()
    }

    #[test]
    fn autofit_table_keeps_explicit_dxa_width_wider_than_text_area() {
        let content = vec![vec![Some((20.0, 100.0, [20.0; 2])); 2]];
        for indent in [0.0, 100.0] {
            let block = autofit_table_with_width(13500.0, "dxa", indent);
            assert_eq!(
                resolve_content_fitted_column_widths(&block, 600.0, Some(&content)),
                (vec![450.0, 450.0], true),
                "indent {indent}"
            );
        }
    }

    #[test]
    fn autofit_table_with_unknown_content_keeps_explicit_dxa_width_wider_than_text_area() {
        let block = autofit_table_with_width(13500.0, "dxa", 0.0);
        let content = vec![vec![None, Some((20.0, 100.0, [20.0; 2]))]];
        assert_eq!(
            resolve_content_fitted_column_widths(&block, 600.0, Some(&content)),
            (vec![450.0, 450.0], false)
        );
    }

    #[test]
    fn autofit_table_shrinks_stated_cells_to_explicit_dxa_width_narrower_than_text_area() {
        let block = autofit_table_with_width(7500.0, "dxa", 0.0);
        let content = vec![vec![Some((20.0, 100.0, [20.0; 2])); 2]];
        assert_eq!(
            resolve_content_fitted_column_widths(&block, 600.0, Some(&content)),
            (vec![250.0, 250.0], true)
        );
    }

    #[test]
    fn autofit_table_clamps_pct_width_to_text_area_and_lets_auto_width_follow_stated_cells() {
        let content = vec![vec![Some((20.0, 100.0, [20.0; 2])); 2]];
        for (value, width_type, expected) in [
            (7500.0, "pct", vec![300.0, 300.0]),
            (0.0, "auto", vec![450.0, 450.0]),
        ] {
            let block = autofit_table_with_width(value, width_type, 0.0);
            assert_eq!(
                resolve_content_fitted_column_widths(&block, 600.0, Some(&content)),
                (expected, true),
                "{width_type}"
            );
        }
    }

    #[test]
    fn autofit_exceeds_preferred_cell_width_only_for_content_minimums() {
        for (minimum, maximum, expected) in [
            (40.0, 238.34, 100.0),
            (120.0, 238.34, 120.0),
            (20.0, 50.0, 100.0),
        ] {
            let block: TableBlock = serde_json::from_value(json!({
                "id": 0, "layoutMode": "autofit", "gridWidths": [300],
                "rows": [{"id": 0, "cells": [
                    {"id": 0, "blocks": [], "preferredWidth": {"value": 1500, "type": "dxa"},
                     "minContentWidth": minimum, "maxContentWidth": maximum}
                ]}]
            }))
            .unwrap();
            assert_eq!(resolve_table_column_widths(&block, 600.0), vec![expected]);
        }
    }

    #[test]
    fn empty_columns_share_the_room_that_a_long_word_leaves() {
        let fitted = |word: f64, empty: usize, room: f64| {
            let cell = |need: f64| json!({"id": 0, "blocks": [], "minContentWidth": need, "maxContentWidth": need});
            let mut cells = vec![cell(word)];
            cells.extend((0..empty).map(|_| cell(0.0)));
            let columns = vec![room / (empty + 1) as f64; empty + 1];
            let block: TableBlock = serde_json::from_value(json!({
                "id": 0, "layoutMode": "autofit", "columnWidths": columns,
                "rows": [{"id": 0, "cells": cells}]
            }))
            .unwrap();
            content_only_column_widths(block, room).unwrap()
        };
        for (word, empty, room, least) in [(585.0, 2, 601.73, 8.0), (10.0, 11, 150.0, 12.0)] {
            let widths = fitted(word, empty, room);
            assert!(widths[0] >= word - 1e-6, "{widths:?}");
            assert!(widths.iter().sum::<f64>() <= room + 1e-6, "{widths:?}");
            assert!(
                widths[1..].iter().all(|width| *width >= least - 1e-6),
                "{widths:?}"
            );
        }
    }

    #[test]
    fn fitting_holds_the_words_of_merged_cells_that_overlap() {
        let word = |need: f64, span: u32| {
            json!({"id": 0, "blocks": [], "colSpan": span,
                   "minContentWidth": need, "maxContentWidth": need})
        };
        let fitted_beside = |outer: f64, first: f64, second: f64| {
            let block: TableBlock = serde_json::from_value(json!({
                "id": 0, "layoutMode": "autofit", "columnWidths": [60, 480, 60],
                "rows": [
                    {"id": 0, "cells": [word(first, 2), word(outer, 1)]},
                    {"id": 1, "cells": [word(outer, 1), word(second, 2)]}
                ]
            }))
            .unwrap();
            content_only_column_widths(block, 600.0).unwrap()
        };
        let fitted = |first: f64, second: f64| fitted_beside(0.0, first, second);
        for (first, second) in [(518.0, 518.0), (518.0, 300.0), (560.0, 560.0)] {
            let widths = fitted(first, second);
            assert!(widths.iter().sum::<f64>() < 600.0 + 1e-6, "{widths:?}");
            assert!(widths[0] + widths[1] >= first - 1e-6, "{widths:?}");
            assert!(widths[1] + widths[2] >= second - 1e-6, "{widths:?}");
            assert!(
                widths.iter().all(|width| *width >= 14.0 - 1e-6),
                "{widths:?}"
            );
        }
        // Beside narrow cells the words get the room that an empty column would have.
        let widths = fitted_beside(5.0, 590.0, 590.0);
        assert!(widths.iter().sum::<f64>() < 600.0 + 1e-6, "{widths:?}");
        assert!(
            widths[0] >= 5.0 - 1e-6 && widths[2] >= 5.0 - 1e-6,
            "{widths:?}"
        );
        assert!(widths[0] + widths[1] >= 590.0 - 1e-6, "{widths:?}");
        assert!(widths[1] + widths[2] >= 590.0 - 1e-6, "{widths:?}");
        // Words longer than the room still shrink in proportion.
        assert!((fitted(700.0, 700.0).iter().sum::<f64>() - 600.0).abs() < 1e-6);
    }

    #[test]
    fn autofit_caps_unpriced_cells_in_a_column_with_a_preferred_width() {
        let mut block: TableBlock = serde_json::from_value(json!({
            "id": 0, "layoutMode": "autofit", "gridWidths": [300],
            "rows": [
                {"id": 0, "cells": [
                    {"id": 0, "blocks": [], "preferredWidth": {"value": 1500, "type": "dxa"},
                     "minContentWidth": 20, "maxContentWidth": 50}
                ]},
                {"id": 1, "cells": [
                    {"id": 1, "blocks": [], "minContentWidth": 40, "maxContentWidth": 238.34}
                ]}
            ]
        }))
        .unwrap();
        assert_eq!(resolve_table_column_widths(&block, 600.0), vec![100.0]);
        block.rows[1].cells[0].min_content_width = Some(120.0);
        assert_eq!(resolve_table_column_widths(&block, 600.0), vec![120.0]);
    }

    #[test]
    fn autofit_applies_individual_constraints_before_spanning_cells_in_any_row_order() {
        for spanning_preferred in [false, true] {
            let mut block: TableBlock = serde_json::from_value(json!({
                "id": 0, "layoutMode": "autofit", "gridWidths": [300, 300],
                "rows": [
                    {"id": 0, "cells": [
                        {"id": 0, "blocks": [], "colSpan": 2,
                         "minContentWidth": 300, "maxContentWidth": 300}
                    ]},
                    {"id": 1, "cells": [
                        {"id": 1, "blocks": [], "minContentWidth": 20, "maxContentWidth": 20},
                        {"id": 2, "blocks": [], "minContentWidth": 280, "maxContentWidth": 280}
                    ]}
                ]
            }))
            .unwrap();
            if spanning_preferred {
                block.rows[0].cells[0].width = Some(300.0);
            }
            assert_eq!(
                resolve_table_column_widths(&block, 600.0),
                vec![20.0, 280.0]
            );
            block.rows.reverse();
            assert_eq!(
                resolve_table_column_widths(&block, 600.0),
                vec![20.0, 280.0]
            );
        }
    }

    #[test]
    fn autofit_nowrap_uses_unwrapped_content_width_for_all_preferences() {
        for (preferred, expected) in [
            (json!({"value": 1500, "type": "dxa"}), 642.99),
            (json!({"value": 12000, "type": "dxa"}), 800.0),
            (json!({"value": 0, "type": "auto"}), 642.99),
            (json!({"value": 4500, "type": "auto"}), 642.99),
            (json!({"value": 500, "type": "pct"}), 642.99),
        ] {
            let mut block: TableBlock = serde_json::from_value(json!({
                "id": 0, "layoutMode": "autofit", "gridWidths": [100],
                "rows": [{"id": 0, "cells": [
                    {"id": 0, "blocks": [], "preferredWidth": preferred,
                     "minContentWidth": 40, "maxContentWidth": 642.99, "noWrap": true}
                ]}]
            }))
            .unwrap();
            assert_eq!(resolve_table_column_widths(&block, 1000.0), vec![expected]);
            let cell = &mut block.rows[0].cells[0];
            let preferred = cell.preferred_width.take().unwrap();
            cell.width_value = preferred.value;
            cell.width_type = preferred.r#type;
            assert_eq!(resolve_table_column_widths(&block, 1000.0), vec![expected]);
        }
    }

    #[test]
    fn autofit_nowrap_absolute_preferences_are_floors_during_flexible_shrinkage() {
        let block: TableBlock = serde_json::from_value(json!({
            "id": 0, "layoutMode": "autofit", "gridWidths": [100, 200],
            "rows": [{"id": 0, "cells": [
                {"id": 0, "blocks": [], "widthValue": 1500, "widthType": "dxa",
                 "minContentWidth": 40, "maxContentWidth": 642.99, "noWrap": true},
                {"id": 1, "blocks": [], "minContentWidth": 20, "maxContentWidth": 200}
            ]}]
        }))
        .unwrap();
        assert_eq!(
            resolve_table_column_widths(&block, 150.0),
            vec![100.0, 50.0]
        );
    }

    #[test]
    fn nowrap_reclaims_fractional_flex_only_from_automatic_neighbors() {
        for preferred in [
            json!({"value": 0, "type": "auto"}),
            json!({"value": 0, "type": "nil"}),
            json!({"value": 8400, "type": "dxa"}),
        ] {
            let mut block: TableBlock = serde_json::from_value(json!({
                "id": 0, "layoutMode": "autofit", "gridWidths": [48, 48],
                "rows": [{"id": 0, "cells": [
                    {"id": 0, "blocks": [], "widthValue": 0, "widthType": "auto",
                     "minContentWidth": 26.6953125, "maxContentWidth": 47.140625},
                    {"id": 1, "blocks": [], "preferredWidth": preferred,
                     "minContentWidth": 53.3515625, "maxContentWidth": 557.6953125}
                ]}]
            }))
            .unwrap();
            let budget = 9026.0 / 15.0;
            let ordinary = resolve_table_column_widths(&block, budget);
            block.rows[0].cells[0].no_wrap = Some(true);
            let widths = resolve_table_column_widths(&block, budget);
            if preferred["type"] == "dxa" {
                assert_eq!(widths.len(), ordinary.len());
                for (width, expected) in widths.iter().zip(&ordinary) {
                    assert!((width - expected).abs() < 1e-9);
                }
                assert!(widths[0] < 47.140625 - WIDEN_TOLERANCE_PX);
            } else {
                let shortfall = 47.140625 - ordinary[0];
                assert!(shortfall > 0.1 && shortfall < 0.2);
                assert_close_to(widths[0], 47.140625, 6);
                assert_close_to(widths[1], budget - 47.140625, 6);
                assert!(widths[1] < ordinary[1]);
                assert!(widths[1] >= 53.3515625);
            }
            assert_close_to(widths.iter().sum(), budget, 6);
        }
    }

    #[test]
    fn autofit_nowrap_grows_only_into_spare_table_width() {
        let block: TableBlock = serde_json::from_value(json!({
            "id": 0, "layoutMode": "autofit", "gridWidths": [100, 200],
            "rows": [{"id": 0, "cells": [
                {"id": 0, "blocks": [], "widthValue": 1500, "widthType": "dxa",
                 "minContentWidth": 40, "maxContentWidth": 642.99, "noWrap": true},
                {"id": 1, "blocks": [], "minContentWidth": 20, "maxContentWidth": 200}
            ]}]
        }))
        .unwrap();
        assert_eq!(
            resolve_table_column_widths(&block, 700.0),
            vec![500.0, 200.0]
        );
    }

    #[test]
    fn nowrap_absolute_growth_does_not_take_automatic_neighbor_width() {
        for preferred in [false, true] {
            for (budget, maximum, expected) in [
                (150.0, 120.0, vec![100.0, 50.0]),
                (320.0, 160.0, vec![120.0, 200.0]),
            ] {
                let mut block: TableBlock = serde_json::from_value(json!({
                    "id": 0, "layoutMode": "autofit", "gridWidths": [100, 200],
                    "rows": [{"id": 0, "cells": [
                        {"id": 0, "blocks": [], "widthValue": 1500, "widthType": "dxa",
                         "minContentWidth": 40, "maxContentWidth": maximum, "noWrap": true},
                        {"id": 1, "blocks": [], "widthValue": 0, "widthType": "auto",
                         "minContentWidth": 20, "maxContentWidth": 200}
                    ]}]
                }))
                .unwrap();
                if preferred {
                    let cell = &mut block.rows[0].cells[0];
                    let width = serde_json::from_value(json!({
                        "value": cell.width_value.take(), "type": cell.width_type.take()
                    }))
                    .unwrap();
                    cell.preferred_width = Some(width);
                }
                assert_eq!(resolve_table_column_widths(&block, budget), expected);
            }
        }
    }

    #[test]
    fn merged_nowrap_cell_that_fits_its_columns_adds_no_floor_to_the_narrow_one() {
        let block: TableBlock = serde_json::from_value(json!({
            "id": 0, "layoutMode": "autofit", "gridWidths": [200, 40, 100],
            "rows": [
                {"id": 0, "cells": [
                    {"id": 0, "blocks": [], "colSpan": 2, "widthValue": 3530, "widthType": "pct",
                     "minContentWidth": 40, "maxContentWidth": 220, "noWrap": true},
                    {"id": 1, "blocks": [], "widthValue": 1470, "widthType": "pct",
                     "minContentWidth": 10, "maxContentWidth": 30}
                ]},
                {"id": 1, "cells": [
                    {"id": 2, "blocks": [], "widthValue": 2940, "widthType": "pct",
                     "minContentWidth": 10, "maxContentWidth": 30},
                    {"id": 3, "blocks": [], "widthValue": 590, "widthType": "pct",
                     "minContentWidth": 10, "maxContentWidth": 30},
                    {"id": 4, "blocks": [], "widthValue": 1470, "widthType": "pct",
                     "minContentWidth": 10, "maxContentWidth": 30}
                ]}
            ]
        }))
        .unwrap();
        let widths = resolve_table_column_widths(&block, 340.0);
        assert!(widths[0] + widths[1] >= 220.0 - 0.5, "{widths:?}");
        assert!(widths[1] <= 40.5, "{widths:?}");
        assert!(widths[2] >= 99.5, "{widths:?}");
    }

    #[test]
    fn full_width_autofit_nowrap_preserves_neighbor_columns() {
        let block: TableBlock = serde_json::from_value(json!({
            "id": 0, "layoutMode": "autofit", "gridWidths": [100, 200],
            "width": 4500, "widthType": "dxa",
            "rows": [{"id": 0, "cells": [
                {"id": 0, "blocks": [], "widthValue": 1500, "widthType": "dxa",
                 "minContentWidth": 40, "maxContentWidth": 642.99, "noWrap": true},
                {"id": 1, "blocks": [], "widthValue": 3000, "widthType": "dxa",
                 "minContentWidth": 20, "maxContentWidth": 200}
            ]}]
        }))
        .unwrap();
        assert_eq!(
            resolve_table_column_widths(&block, 300.0),
            vec![100.0, 200.0]
        );
    }

    #[test]
    fn nowrap_numeric_minimums_fit_before_breakable_content_uses_grid_slack() {
        let block: TableBlock = serde_json::from_value(json!({
            "id": 0, "layoutMode": "autofit", "gridWidths": [66.667, 42.733],
            "columnWidths": [66.667, 42.733], "width": 1395, "widthType": "dxa",
            "rows": [{"id": 0, "cells": [
                {"id": 0, "blocks": [], "widthValue": 1000, "widthType": "dxa",
                 "minContentWidth": 66.048, "maxContentWidth": 69.666, "noWrap": true},
                {"id": 1, "blocks": [], "widthValue": 606, "widthType": "dxa",
                 "minContentWidth": 42.720, "maxContentWidth": 42.720, "noWrap": true}
            ]}]
        }))
        .unwrap();
        let widths = resolve_table_column_widths(&block, 109.4);
        assert!(widths[0] >= 66.048 - 0.001);
        assert!(widths[1] >= 42.720 - 0.001);
        assert!(widths.iter().sum::<f64>() <= 109.4 + 0.001);
        let ordinary = resolve_base_column_widths(&block, 85.0, 85.0, None).0;
        let constrained = resolve_table_column_widths(&block, 85.0);
        assert_eq!(constrained, ordinary);
        assert_close_to(constrained.iter().sum(), 93.0, 6);
    }

    /// `oxi-en-administrative-04`, measured off Word's own `reference.pdf`: an
    /// `auto` first column whose `w:gridCol` of 2143tw no longer fits the
    /// heading Word lays out at 110.028pt, so Word widens it to 111.805pt and
    /// leaves the three priced columns on their `w:tcW`.
    fn administrative_04_table() -> TableBlock {
        let priced =
            |value: f64| json!({ "id": 0, "blocks": [], "widthValue": value, "widthType": "dxa" });
        serde_json::from_value(json!({
            "id": 0,
            "rows": [{ "id": 0, "cells": [
                { "id": 0, "blocks": [], "widthValue": 0, "widthType": "auto" },
                priced(1821.0),
                priced(2410.0),
                priced(2410.0),
            ] }],
            "columnWidths": [142.866_666, 121.4, 160.666_666, 160.666_666],
            "width": 0,
            "widthType": "auto",
        }))
        .unwrap()
    }

    #[test]
    fn an_unpriced_column_widens_to_its_content_inside_the_leftover_budget() {
        let block = administrative_04_table();
        let mut widths = resolve_table_column_widths(&block, 601.333_333);
        assert_eq!(content_sized_columns(&block, 601.333_333, &widths), vec![0]);
        // 110.028pt of heading plus the 15tw cell margins Word reserves.
        grow_content_sized_columns(&block, 601.333_333, &[148.704, 0.0, 0.0, 0.0], &mut widths);
        assert_close_to(widths[0], 148.704, 3);
        assert_close_to(widths[1], 121.4, 3);
        assert_close_to(widths[2], 160.666_666, 3);
        assert_close_to(widths[3], 160.666_666, 3);
        // Word's own rules sit 0.37px further out; the declared grid was 5.84px short.
        assert!((widths[0] - 149.073).abs() < 0.5);
    }

    #[test]
    fn a_table_that_states_its_own_width_keeps_the_declared_grid() {
        let mut block = administrative_04_table();
        block.width = Some(8784.0);
        block.width_type = Some("dxa".to_owned());
        let widths = resolve_table_column_widths(&block, 601.333_333);
        assert_eq!(
            content_sized_columns(&block, 601.333_333, &widths),
            Vec::<usize>::new()
        );
    }

    #[test]
    fn demands_beyond_the_leftover_budget_are_shared_in_proportion() {
        let block: TableBlock = serde_json::from_value(json!({
            "id": 0,
            "rows": [{ "id": 0, "cells": [plain_cell(), plain_cell()] }],
            "columnWidths": [100.0, 100.0],
        }))
        .unwrap();
        let mut widths = resolve_table_column_widths(&block, 260.0);
        assert_eq!(content_sized_columns(&block, 260.0, &widths), vec![0, 1]);
        grow_content_sized_columns(&block, 260.0, &[160.0, 120.0], &mut widths);
        assert_close_to(widths[0], 145.0, 6);
        assert_close_to(widths[1], 115.0, 6);
        assert_close_to(widths[0] + widths[1], 260.0, 6);
    }

    #[test]
    fn a_column_short_of_its_longest_word_takes_equal_shares_from_the_others() {
        let mut widths = vec![50.0, 100.0, 100.0, 100.0];
        assert!(widen_columns_to_minimums(
            &mut widths,
            &[80.0, 20.0, 20.0, 20.0]
        ));
        assert_eq!(widths, vec![80.0, 90.0, 90.0, 90.0]);
    }

    #[test]
    fn a_donor_column_stops_at_its_own_longest_word() {
        let mut widths = vec![50.0, 60.0, 100.0];
        assert!(widen_columns_to_minimums(&mut widths, &[80.0, 55.0, 20.0]));
        assert_eq!(widths, vec![80.0, 55.0, 75.0]);
    }

    #[test]
    fn a_pinned_column_neither_grows_nor_gives() {
        let mut widths = vec![50.0, 100.0, 100.0];
        assert!(widen_columns_to_minimums(
            &mut widths,
            &[80.0, f64::NAN, 20.0]
        ));
        assert_eq!(widths, vec![80.0, 100.0, 70.0]);
    }

    #[test]
    fn columns_stay_put_when_every_word_fits_or_the_others_cannot_spare_the_room() {
        let mut widths = vec![50.0, 60.0];
        assert!(!widen_columns_to_minimums(&mut widths, &[50.0, 20.0]));
        assert!(!widen_columns_to_minimums(&mut widths, &[80.0, 55.0]));
        assert_eq!(widths, vec![50.0, 60.0]);
    }

    #[test]
    fn a_fixed_layout_table_is_never_content_sized() {
        let mut block = administrative_04_table();
        block.layout_mode = Some("fixed".to_owned());
        let widths = resolve_table_column_widths(&block, 601.333_333);
        assert_eq!(
            content_sized_columns(&block, 601.333_333, &widths),
            Vec::<usize>::new()
        );
    }

    #[test]
    fn a_grid_that_already_fills_the_budget_never_grows() {
        let block: TableBlock = serde_json::from_value(json!({
            "id": 0,
            "rows": [{ "id": 0, "cells": [plain_cell(), plain_cell()] }],
            "columnWidths": [100.0, 100.0],
        }))
        .unwrap();
        let widths = resolve_table_column_widths(&block, 200.0);
        assert_eq!(
            content_sized_columns(&block, 200.0, &widths),
            Vec::<usize>::new()
        );
    }
}
