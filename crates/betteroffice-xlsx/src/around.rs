//! A render of a cell range widened by rows and columns of context.

use ooxml_raster::Compared;
use serde::{Deserialize, Serialize};
use xlsx_model::{CellRange, CellRef, MAX_COLS, MAX_ROWS, SheetId};
use xlsx_render::Viewport;
use xlsx_render::region::viewport_for_range_with_geometry;

use crate::{Error, RenderOptions, Result, Workbook};

/// A cell range of one sheet.
#[derive(Debug, Clone, Copy, PartialEq, Eq, Serialize, Deserialize)]
pub struct Anchor {
    pub sheet: SheetId,
    pub range: CellRange,
}

/// Rows and columns of context kept on every side of the anchor.
#[derive(Debug, Clone, Copy, PartialEq, Eq, Default, Serialize, Deserialize)]
pub struct Margin {
    pub rows: u32,
    pub cols: u32,
}

/// What to render and how much context to keep.
#[derive(Debug, Clone, Copy, PartialEq, Serialize, Deserialize)]
pub struct RenderAround {
    pub anchor: Anchor,
    pub margin: Margin,
    pub scale: f32,
    pub max_width: Option<u32>,
    pub max_height: Option<u32>,
}

/// The anchor's range widened by its margin, as a PNG.
#[derive(Debug, Clone, PartialEq)]
pub struct RenderedArea {
    pub png: Vec<u8>,
    /// The sheet index.
    pub page: Option<u32>,
    /// The widened range that was rendered.
    pub range: CellRange,
    /// The rendered range in sheet CSS pixels.
    pub bounds: Viewport,
    /// The anchor in sheet CSS pixels.
    pub anchor_bounds: Vec<Viewport>,
    pub width: u32,
    pub height: u32,
    /// Where each half of a rendered change lies in `png`; `None` for a plain crop.
    pub compared: Option<Compared>,
}

fn cell(row: u32, col: u32) -> CellRef {
    CellRef {
        row,
        col,
        abs_row: false,
        abs_col: false,
    }
}

impl Workbook {
    /// `render_sheet` of the anchor widened by the margin and clamped to the sheet's edges.
    pub fn render_around(&self, request: &RenderAround) -> Result<RenderedArea> {
        let Anchor { sheet, range } = request.anchor;
        self.sheet(sheet)?;
        if range.start.row > range.end.row
            || range.start.col > range.end.col
            || range.end.row >= MAX_ROWS
            || range.end.col >= MAX_COLS
        {
            return Err(Error::InvalidOperation(
                "anchor is not a range inside the sheet".to_owned(),
            ));
        }
        let widened = CellRange {
            start: cell(
                range.start.row.saturating_sub(request.margin.rows),
                range.start.col.saturating_sub(request.margin.cols),
            ),
            end: cell(
                range
                    .end
                    .row
                    .saturating_add(request.margin.rows)
                    .min(MAX_ROWS - 1),
                range
                    .end
                    .col
                    .saturating_add(request.margin.cols)
                    .min(MAX_COLS - 1),
            ),
        };
        let rendered = self.render_sheet(
            sheet,
            &RenderOptions {
                range: Some(widened),
                scale: request.scale,
                max_width: request.max_width,
                max_height: request.max_height,
            },
        )?;
        let geometry = self.sheet_geometry(sheet)?;
        let mut bounds = viewport_for_range_with_geometry(&geometry, widened);
        bounds.width =
            crate::workbook::capped_extent(bounds.width, request.max_width, request.scale);
        bounds.height =
            crate::workbook::capped_extent(bounds.height, request.max_height, request.scale);
        let right = bounds.x + bounds.width;
        let bottom = bounds.y + bounds.height;
        let drawn = |start: u32, end: u32, edge: f32, offset: &dyn Fn(u32) -> f32| {
            (start..=end)
                .take_while(|index| *index == start || offset(*index) < edge)
                .last()
                .unwrap_or(start)
        };
        let widened = CellRange {
            start: widened.start,
            end: cell(
                drawn(widened.start.row, widened.end.row, bottom, &|row| {
                    geometry.row_y(row)
                }),
                drawn(widened.start.col, widened.end.col, right, &|col| {
                    geometry.col_x(col)
                }),
            ),
        };
        Ok(RenderedArea {
            png: rendered.bytes,
            page: Some(sheet.0),
            range: widened,
            bounds,
            anchor_bounds: vec![viewport_for_range_with_geometry(&geometry, range)],
            width: rendered.width,
            height: rendered.height,
            compared: None,
        })
    }
}
