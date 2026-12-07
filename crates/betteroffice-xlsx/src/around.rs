//! A render of a cell range widened by rows and columns of context.

use serde::{Deserialize, Serialize};
use xlsx_model::{CellRange, CellRef, MAX_COLS, MAX_ROWS, SheetId};
use xlsx_render::Viewport;
use xlsx_render::region::viewport_for_range_with_geometry;

use crate::workbook::capped_extent;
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
}

fn cell(row: u32, col: u32) -> CellRef {
    CellRef {
        row,
        col,
        abs_row: false,
        abs_col: false,
    }
}

fn scale_to_fit(scale: f32, extent: f32, cap: Option<u32>) -> f32 {
    let Some(cap) = cap.filter(|_| extent > 0.0) else {
        return scale;
    };
    let limit = f64::from(cap) / f64::from(extent);
    let scale = scale.min(limit as f32);
    if f64::from(scale) > limit {
        scale.next_down()
    } else {
        scale
    }
}

fn first_index(mut start: u32, mut end: u32, mut matches: impl FnMut(u32) -> bool) -> u32 {
    while start < end {
        let mid = start + (end - start) / 2;
        if matches(mid) {
            end = mid;
        } else {
            start = mid + 1;
        }
    }
    start
}

fn crop_axis(
    widened: (u32, u32),
    anchor: (u32, u32),
    limit: f32,
    offset: impl Fn(u32) -> f32,
) -> (u32, u32, f32) {
    let anchor_edge = offset(anchor.1 + 1);
    let start = first_index(widened.0, anchor.0, |index| {
        anchor_edge - offset(index) <= limit
    });
    let origin = offset(start);
    let extent = offset(widened.1 + 1) - origin;
    let end = if extent <= limit {
        widened.1
    } else {
        first_index(anchor.1 + 1, widened.1 + 1, |index| {
            offset(index) - origin >= limit
        }) - 1
    };
    (start, end, extent.min(limit))
}

impl Workbook {
    /// Renders the anchor and as much of the requested margin as fits.
    pub fn render_around(&self, request: &RenderAround) -> Result<RenderedArea> {
        let Anchor { sheet, range } = request.anchor;
        self.sheet(sheet)?;
        if !request.scale.is_finite() || request.scale <= 0.0 {
            return Err(Error::InvalidScale(request.scale));
        }
        if request.max_width == Some(0) || request.max_height == Some(0) {
            return Err(Error::InvalidViewport);
        }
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
        let geometry = self.sheet_geometry(sheet)?;
        let anchor_bounds = viewport_for_range_with_geometry(&geometry, range);
        let scale = scale_to_fit(request.scale, anchor_bounds.width, request.max_width);
        let scale = scale_to_fit(scale, anchor_bounds.height, request.max_height);
        if !scale.is_finite() || scale <= 0.0 {
            return Err(Error::InvalidScale(scale));
        }
        let (top, bottom, height) = crop_axis(
            (widened.start.row, widened.end.row),
            (range.start.row, range.end.row),
            capped_extent(f32::INFINITY, request.max_height, scale),
            |row| geometry.row_y(row),
        );
        let (left, right, width) = crop_axis(
            (widened.start.col, widened.end.col),
            (range.start.col, range.end.col),
            capped_extent(f32::INFINITY, request.max_width, scale),
            |col| geometry.col_x(col),
        );
        let bounds = Viewport {
            x: geometry.col_x(left),
            y: geometry.row_y(top),
            width,
            height,
        };
        let start = cell(top, left);
        let rendered = self.render_unpinned_sheet(
            sheet,
            &RenderOptions {
                range: Some(CellRange {
                    start,
                    end: widened.end,
                }),
                scale,
                max_width: request.max_width,
                max_height: request.max_height,
                ..Default::default()
            },
        )?;
        Ok(RenderedArea {
            png: rendered.bytes,
            page: Some(sheet.0),
            range: CellRange {
                start,
                end: cell(bottom, right),
            },
            bounds,
            anchor_bounds: vec![anchor_bounds],
            width: rendered.width,
            height: rendered.height,
        })
    }
}
