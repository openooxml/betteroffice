use std::collections::BTreeMap;

use betteroffice_xlsx::{
    Cell, CellRange, CellRef, CellValue, GridGeometry, MAX_COLS, MAX_ROWS, RenderOptions,
    Stylesheet,
};
use serde::{Deserialize, Serialize};
use xlsx_model::styles::HAlign;

use super::reading::worksheet;
use super::render_around::{hidden, range_rect};
use super::{Anchor, RenderedArea, XlsxAgentWorkbook, corners};
use crate::crop::check_scale;
use crate::labels::{Spot, draw_labels};
use crate::render::default_scale;
use crate::{DocumentToolError, LabelStyle, LabeledArea, Region, Result};

const MAX_REGIONS: usize = 10_000;

/// Renders a range with its address on each cell that has content. A cell too small for its address
/// has none in the image but is among the regions.
#[derive(Debug, Clone, PartialEq, Serialize, Deserialize)]
#[serde(rename_all = "camelCase", deny_unknown_fields)]
pub struct RenderLabeled {
    pub anchor: Anchor,
    #[serde(default)]
    pub style: LabelStyle,
    #[serde(default = "default_scale")]
    pub scale: f32,
}

impl RenderLabeled {
    pub fn new(anchor: Anchor) -> Self {
        Self {
            anchor,
            style: LabelStyle::default(),
            scale: default_scale(),
        }
    }
}

impl XlsxAgentWorkbook {
    /// Renders a range with its address on each cell that has content. A merged range is one cell.
    pub fn render_labeled(
        &self,
        request: &RenderLabeled,
    ) -> Result<LabeledArea<RenderedArea, Anchor>> {
        let (sheet, id) = self.catalog().resolve(&request.anchor.sheet)?;
        self.refuse_frozen_panes(sheet)?;
        let range = corners(&request.anchor.range)?;
        check_scale(request.scale)?;
        let book = &self.workbook;
        let styles = &book.model().styles;
        let geometry = GridGeometry::new(book.sheet(sheet)?, styles);
        let bounds = range_rect(&geometry, range);
        if bounds.width <= 0.0 || bounds.height <= 0.0 {
            return Err(hidden());
        }
        let options = RenderOptions {
            range: Some(range),
            scale: request.scale,
            ..RenderOptions::default()
        };
        let mut rendered = book.render_sheet(sheet, &options)?;
        let sheet = book.sheet(sheet)?;

        let mut merges: Vec<_> = sheet
            .merges
            .iter()
            .filter(|cells| overlap(**cells, range).is_some())
            .copied()
            .collect();
        merges.sort_by_key(|cells| (cells.start.row, cells.start.col));
        // The cells come row by row. Merges do not overlap, so of those that have started, only
        // the nearest one to the left can hold a cell.
        let mut coming = merges.iter().peekable();
        let mut started = BTreeMap::new();
        let mut in_merge = |at: CellRef| {
            while let Some(cells) = coming.next_if(|cells| cells.start.row <= at.row) {
                started.insert(cells.start.col, cells.end);
            }
            while let Some((&col, &end)) = started.range(..=at.col).next_back() {
                if at.row <= end.row {
                    return at.col <= end.col;
                }
                started.remove(&col);
            }
            false
        };
        let merged = merges
            .iter()
            .filter_map(|cells| Some((*cells, sheet.cell(cells.start)?)));
        let single = sheet
            .iter_cells_in_rect(
                range.start.row..range.end.row + 1,
                range.start.col..range.end.col + 1,
            )
            .filter(|(at, _)| !in_merge(*at))
            .map(|(at, cell)| (CellRange { start: at, end: at }, cell));
        let mut cells: Vec<_> = merged
            .chain(single)
            .filter(|(_, cell)| !matches!(cell.value, CellValue::Empty))
            .take(MAX_REGIONS + 1)
            .collect();
        if cells.len() > MAX_REGIONS {
            return Err(DocumentToolError::new(
                "LIMIT_EXCEEDED",
                format!("the range has more than {MAX_REGIONS} cells to label; use a smaller one"),
            ));
        }
        cells.sort_by_key(|(cells, _)| (cells.start.row, cells.start.col));
        let (regions, spots): (Vec<_>, Vec<_>) = cells
            .into_iter()
            .filter_map(|(cells, cell)| {
                let bounds = range_rect(&geometry, overlap(cells, range)?);
                let region = Region {
                    label: cells.start.to_a1(),
                    anchor: Anchor {
                        sheet: id.clone(),
                        range: cells.to_a1(),
                    },
                    bounds,
                };
                (bounds.width > 0.0 && bounds.height > 0.0).then(|| (region, spot(cell, styles)))
            })
            .unzip();
        rendered.bytes = draw_labels(
            rendered.bytes,
            bounds,
            request.scale,
            &regions,
            &spots,
            request.style,
        )?;
        let area = self.area(rendered, id, &geometry, range, range, request.scale);
        Ok(LabeledArea { area, regions })
    }

    /// The cell at a point of a sheet, or the merged range that covers it; `None` outside of the
    /// grid. The point is in the units of `bounds`: `bounds.x + pixel / scale` for an image.
    pub fn hit_test(&self, sheet: &str, x: f64, y: f64) -> Result<Option<Anchor>> {
        let (sheet, id) = self.catalog().resolve(sheet)?;
        worksheet(&self.entries()?[sheet.0 as usize])?;
        let sheet = self.workbook.sheet(sheet)?;
        let geometry = GridGeometry::new(sheet, &self.workbook.model().styles);
        let grid = CellRange {
            start: CellRef::new(0, 0),
            end: CellRef::new(MAX_ROWS - 1, MAX_COLS - 1),
        };
        if !range_rect(&geometry, grid).contains(x, y) {
            return Ok(None);
        }
        let mut at = CellRef::new(geometry.row_at_y(y as f32), geometry.col_at_x(x as f32));
        // Far from the origin, a point just before an edge is rounded onto it.
        while f64::from(geometry.row_y(at.row)) > y {
            at.row -= 1;
        }
        while f64::from(geometry.col_x(at.col)) > x {
            at.col -= 1;
        }
        let merge = sheet.merges.iter().find(|cells| cells.contains(at));
        let cells = merge.copied().unwrap_or(CellRange { start: at, end: at });
        Ok(Some(Anchor {
            sheet: id,
            range: cells.to_a1(),
        }))
    }
}

fn overlap(a: CellRange, b: CellRange) -> Option<CellRange> {
    let start = CellRef::new(a.start.row.max(b.start.row), a.start.col.max(b.start.col));
    let end = CellRef::new(a.end.row.min(b.end.row), a.end.col.min(b.end.col));
    (start.row <= end.row && start.col <= end.col).then_some(CellRange { start, end })
}

/// The corner that the content of a cell leaves free.
fn spot(cell: &Cell, styles: &Stylesheet) -> Spot {
    let format = cell.style.and_then(|style| styles.xf(style));
    let align = format.and_then(|format| format.alignment.as_ref()?.h);
    let right = match align {
        Some(HAlign::Right) => true,
        Some(HAlign::General) | None => matches!(cell.value, CellValue::Number { .. }),
        Some(_) => false,
    };
    if right { Spot::TopLeft } else { Spot::TopRight }
}
