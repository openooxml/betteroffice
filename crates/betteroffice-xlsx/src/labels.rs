//! Labelled renders: the regions of a sheet render, the ids drawn on them, and hit testing a pixel.

use ooxml_raster::{LabelStyle, Mark, TagSpot};
use serde::{Deserialize, Serialize};
use xlsx_model::addr::col_to_letters;
use xlsx_model::{CellRange, CellRef, CellValue, HAlign, MAX_COLS, MAX_ROWS, SheetId};
use xlsx_render::Viewport;

use crate::{Anchor, Result, Workbook};

pub use ooxml_raster::Bounds;

/// A labelled element of a rendered sheet, bounds in image pixels.
pub type Region = ooxml_raster::Region<Anchor>;

/// The most regions a render returns; later cells are left out.
pub const MAX_REGIONS: usize = 10_000;

/// What the regions and labels of a render stand for.
#[derive(Debug, Clone, Copy, PartialEq, Eq, Default, Serialize, Deserialize)]
#[serde(rename_all = "camelCase")]
pub enum LabelLevel {
    /// One region per non-empty cell, labelled by its address, such as `B7`.
    #[default]
    Cells,
    /// One region per column and row, labelled by its header: `B` and `7`.
    Headers,
    /// One region per defined name that refers to a range on the sheet, labelled `n1`, `n2`.
    Names,
}

/// Draws a label on each region of the render.
#[derive(Debug, Clone, Copy, PartialEq, Eq, Default, Serialize, Deserialize)]
#[serde(rename_all = "camelCase")]
pub struct LabelOptions {
    pub level: LabelLevel,
    pub style: LabelStyle,
}

impl Workbook {
    /// The marks to draw for `regions`: tags in the corner of a cell opposite its content (left
    /// for right-aligned content, right otherwise), at the top for cells and column headers and at
    /// the bottom for row headers, which sit in the first cell of their column or row. Name tags
    /// go beside their range.
    pub(crate) fn marks<'a>(&self, regions: &'a [Region], level: LabelLevel) -> Vec<Mark<'a>> {
        let is_column = |region: &Region| {
            region.anchor.range.start.row == 0 && region.anchor.range.end.row == MAX_ROWS - 1
        };
        let first_column = regions.iter().find(|region| is_column(region));
        let first_row = regions.iter().find(|region| !is_column(region));
        let first_col_index = first_column.map_or(0, |region| region.anchor.range.start.col);
        let first_row_index = first_row.map_or(0, |region| region.anchor.range.start.row);
        regions
            .iter()
            .map(|region| {
                let mark = Mark::new(&region.label, region.bounds);
                let sheet = region.anchor.sheet;
                match level {
                    LabelLevel::Cells => {
                        let at = region.anchor.range.start;
                        let spot = if self.right_aligned(sheet, at) {
                            TagSpot::TopLeft
                        } else {
                            TagSpot::TopRight
                        };
                        mark.at(spot, region.bounds)
                    }
                    LabelLevel::Names => mark,
                    LabelLevel::Headers if is_column(region) => {
                        let height =
                            first_row.map_or(region.bounds.height, |row| row.bounds.height);
                        let at = cell(first_row_index, region.anchor.range.start.col);
                        let spot = if self.right_aligned(sheet, at) {
                            TagSpot::TopLeft
                        } else {
                            TagSpot::TopRight
                        };
                        mark.at(
                            spot,
                            Bounds {
                                height: height.min(region.bounds.height),
                                ..region.bounds
                            },
                        )
                    }
                    LabelLevel::Headers => {
                        let width =
                            first_column.map_or(region.bounds.width, |col| col.bounds.width);
                        let at = cell(region.anchor.range.start.row, first_col_index);
                        let spot = if self.right_aligned(sheet, at) {
                            TagSpot::BottomLeft
                        } else {
                            TagSpot::BottomRight
                        };
                        mark.at(
                            spot,
                            Bounds {
                                width: width.min(region.bounds.width),
                                ..region.bounds
                            },
                        )
                    }
                }
            })
            .collect()
    }

    /// Whether the cell at `at` shows its content against the right edge.
    fn right_aligned(&self, sheet: SheetId, at: CellRef) -> bool {
        let Ok(sheet) = self.sheet(sheet) else {
            return false;
        };
        let Some(cell) = sheet.cell(at) else {
            return false;
        };
        let explicit = cell
            .style
            .and_then(|style| self.model().styles.xf(style))
            .and_then(|xf| xf.alignment.as_ref())
            .and_then(|alignment| alignment.h);
        match explicit {
            Some(HAlign::Right) => true,
            Some(HAlign::General) | None => matches!(cell.value, CellValue::Number { .. }),
            Some(_) => false,
        }
    }
}

pub(crate) struct View {
    pub sheet: SheetId,
    pub viewport: Viewport,
    pub scale: f32,
    pub width: u32,
    pub height: u32,
}

/// The grid under a render, to turn an image pixel into a cell.
#[derive(Debug, Clone)]
pub(crate) struct Hit {
    sheet: SheetId,
    origin: (f32, f32),
    scale: f32,
    size: (u32, u32),
    first_col: u32,
    col_edges: Vec<f32>,
    first_row: u32,
    row_edges: Vec<f32>,
    merges: Vec<CellRange>,
}

fn cell(row: u32, col: u32) -> CellRef {
    CellRef {
        row,
        col,
        abs_row: false,
        abs_col: false,
    }
}

fn single(row: u32, col: u32) -> CellRange {
    CellRange {
        start: cell(row, col),
        end: cell(row, col),
    }
}

fn name_range(formula: &str, sheet_name: &str) -> Option<CellRange> {
    let (sheet, address) = formula.trim().rsplit_once('!')?;
    let sheet = match sheet
        .strip_prefix('\'')
        .and_then(|rest| rest.strip_suffix('\''))
    {
        Some(quoted) => quoted.replace("''", "'"),
        None => sheet.to_owned(),
    };
    if !sheet.eq_ignore_ascii_case(sheet_name) {
        return None;
    }
    CellRange::parse_a1(&address.replace('$', "")).ok()
}

impl Hit {
    pub(crate) fn at(&self, x: f32, y: f32) -> Option<Anchor> {
        let inside = x.is_finite()
            && y.is_finite()
            && x >= 0.0
            && y >= 0.0
            && x < self.size.0 as f32
            && y < self.size.1 as f32;
        if !inside {
            return None;
        }
        let sheet_x = self.origin.0 + x / self.scale;
        let sheet_y = self.origin.1 + y / self.scale;
        let col = self.col_edges.partition_point(|edge| *edge <= sheet_x);
        let row = self.row_edges.partition_point(|edge| *edge <= sheet_y);
        if col == 0 || row == 0 || col >= self.col_edges.len() || row >= self.row_edges.len() {
            return None;
        }
        let at = cell(
            self.first_row + row as u32 - 1,
            self.first_col + col as u32 - 1,
        );
        let range = self
            .merges
            .iter()
            .find(|merge| merge.contains(at))
            .copied()
            .unwrap_or_else(|| single(at.row, at.col));
        Some(Anchor {
            sheet: self.sheet,
            range,
        })
    }
}

impl Workbook {
    pub(crate) fn describe_render(
        &self,
        view: &View,
        level: LabelLevel,
    ) -> Result<(Vec<Region>, Hit)> {
        let sheet = self.sheet(view.sheet)?;
        let geometry = self.sheet_geometry(view.sheet)?;
        let viewport = view.viewport;
        let right = viewport.x + viewport.width;
        let bottom = viewport.y + viewport.height;
        let first_col = geometry.col_at_x(viewport.x);
        let first_row = geometry.row_at_y(viewport.y);
        let last_col = geometry
            .col_at_x((right - 0.001).max(viewport.x))
            .max(first_col);
        let last_row = geometry
            .row_at_y((bottom - 0.001).max(viewport.y))
            .max(first_row);
        let col_edges: Vec<f32> = (first_col..=last_col + 1)
            .map(|col| geometry.col_x(col))
            .collect();
        let row_edges: Vec<f32> = (first_row..=last_row + 1)
            .map(|row| geometry.row_y(row))
            .collect();
        let merges: Vec<CellRange> = sheet
            .merges
            .iter()
            .filter(|merge| {
                merge.start.row <= last_row
                    && merge.end.row >= first_row
                    && merge.start.col <= last_col
                    && merge.end.col >= first_col
            })
            .copied()
            .collect();
        let bounds_of = |range: CellRange| {
            let left = (geometry.col_x(range.start.col) - viewport.x) * view.scale;
            let top = (geometry.row_y(range.start.row) - viewport.y) * view.scale;
            let right = (geometry.col_x(range.end.col + 1) - viewport.x) * view.scale;
            let bottom = (geometry.row_y(range.end.row + 1) - viewport.y) * view.scale;
            let (left, top) = (left.max(0.0), top.max(0.0));
            let (right, bottom) = (right.min(view.width as f32), bottom.min(view.height as f32));
            (right > left && bottom > top).then_some(Bounds {
                x: left,
                y: top,
                width: right - left,
                height: bottom - top,
            })
        };
        let region = |label: String, range: CellRange| {
            bounds_of(range).map(|bounds| Region {
                label,
                anchor: Anchor {
                    sheet: view.sheet,
                    range,
                },
                bounds,
            })
        };
        let mut regions = Vec::new();
        match level {
            LabelLevel::Cells => {
                for (at, stored) in
                    sheet.iter_cells_in_rect(first_row..last_row + 1, first_col..last_col + 1)
                {
                    if matches!(stored.value, CellValue::Empty) || regions.len() >= MAX_REGIONS {
                        continue;
                    }
                    let covering = merges.iter().find(|merge| merge.contains(at));
                    if covering
                        .is_some_and(|merge| merge.start.row != at.row || merge.start.col != at.col)
                    {
                        continue;
                    }
                    let range = covering.copied().unwrap_or_else(|| single(at.row, at.col));
                    let label = format!("{}{}", col_to_letters(at.col), at.row + 1);
                    regions.extend(region(label, range));
                }
            }
            LabelLevel::Headers => {
                for col in first_col..=last_col {
                    let range = CellRange {
                        start: cell(0, col),
                        end: cell(MAX_ROWS - 1, col),
                    };
                    let visible = CellRange {
                        start: cell(first_row, col),
                        end: cell(last_row, col),
                    };
                    if let Some(found) = region(col_to_letters(col), visible) {
                        regions.push(Region {
                            anchor: Anchor {
                                sheet: view.sheet,
                                range,
                            },
                            ..found
                        });
                    }
                }
                for row in first_row..=last_row {
                    let range = CellRange {
                        start: cell(row, 0),
                        end: cell(row, MAX_COLS - 1),
                    };
                    let visible = CellRange {
                        start: cell(row, first_col),
                        end: cell(row, last_col),
                    };
                    if let Some(found) = region((row + 1).to_string(), visible) {
                        regions.push(Region {
                            anchor: Anchor {
                                sheet: view.sheet,
                                range,
                            },
                            ..found
                        });
                    }
                }
            }
            LabelLevel::Names => {
                for name in &self.model().defined_names {
                    if name.local_sheet.is_some_and(|local| local != view.sheet) {
                        continue;
                    }
                    let Some(range) = name_range(&name.formula, &sheet.name) else {
                        continue;
                    };
                    let found = region(format!("n{}", regions.len() + 1), range);
                    regions.extend(found);
                }
            }
        }
        let hit = Hit {
            sheet: view.sheet,
            origin: (viewport.x, viewport.y),
            scale: view.scale,
            size: (view.width, view.height),
            first_col,
            col_edges,
            first_row,
            row_edges,
            merges,
        };
        Ok((regions, hit))
    }
}
