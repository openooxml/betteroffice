use std::collections::HashMap;
use std::sync::PoisonError;

use betteroffice_xlsx::{
    CellRange, CellRef, Error, GridGeometry, MAX_COLS, MAX_ROWS, SheetId, Viewport, Workbook,
};
use serde::{Deserialize, Serialize};
use serde_json::json;
use xlsx_render::region::viewport_for_range_with_geometry;

use super::XlsxAgentWorkbook;
use crate::render::default_scale;
use crate::{DocumentToolError, Rect, Result};

#[derive(Debug, Clone, PartialEq, Eq, Serialize, Deserialize)]
#[serde(rename_all = "camelCase", deny_unknown_fields)]
pub struct Anchor {
    /// A `sheet:N` ID from an earlier result or an exact sheet name.
    pub sheet: String,
    /// An A1 cell or rectangle without a sheet prefix.
    pub range: String,
}

#[derive(Debug, Clone, Copy, PartialEq, Eq, Default, Serialize, Deserialize)]
#[serde(default, rename_all = "camelCase", deny_unknown_fields)]
pub struct Margin {
    pub rows: u32,
    pub cols: u32,
}

#[derive(Debug, Clone, PartialEq, Serialize, Deserialize)]
#[serde(rename_all = "camelCase", deny_unknown_fields)]
pub struct RenderAround {
    pub anchor: Anchor,
    #[serde(default)]
    pub margin: Margin,
    #[serde(default = "default_scale")]
    pub scale: f32,
    #[serde(skip_serializing_if = "Option::is_none")]
    pub max_width: Option<u32>,
    #[serde(skip_serializing_if = "Option::is_none")]
    pub max_height: Option<u32>,
}

impl RenderAround {
    pub fn new(anchor: Anchor) -> Self {
        Self {
            anchor,
            margin: Margin::default(),
            scale: default_scale(),
            max_width: None,
            max_height: None,
        }
    }
}

#[derive(Debug, Clone, PartialEq, Serialize, Deserialize)]
#[serde(rename_all = "camelCase")]
pub struct RenderedArea {
    #[serde(skip)]
    pub png: Vec<u8>,
    pub version: String,
    pub sheet: String,
    pub range: String,
    pub width: u32,
    pub height: u32,
    pub warnings: Vec<String>,
    pub bounds: Rect,
    pub anchor_bounds: Vec<Rect>,
    pub scale: f32,
}

/// Sheet IDs by sheet name, as the TypeScript package keeps them: a renamed sheet gets a new ID.
#[derive(Default)]
pub(super) struct SheetCatalog {
    entries: Vec<(String, String)>,
    next: usize,
}

impl SheetCatalog {
    pub(super) fn new(workbook: &Workbook) -> Self {
        let mut catalog = Self::default();
        catalog.refresh(workbook);
        catalog
    }

    fn refresh(&mut self, workbook: &Workbook) {
        let sheets = &workbook.model().sheets;
        let names = self.entries.iter().map(|(name, _)| name);
        if names.eq(sheets.iter().map(|sheet| &sheet.name)) {
            return;
        }
        let mut previous: HashMap<_, _> = self.entries.drain(..).collect();
        for sheet in sheets {
            let id = previous.remove(&sheet.name).unwrap_or_else(|| {
                let id = format!("sheet:{}", self.next);
                self.next += 1;
                id
            });
            self.entries.push((sheet.name.clone(), id));
        }
    }

    fn resolve(&mut self, workbook: &Workbook, sheet: &str) -> Result<(SheetId, String)> {
        self.refresh(workbook);
        let entries = &self.entries;
        let index = entries
            .iter()
            .position(|(_, id)| id == sheet)
            .or_else(|| entries.iter().position(|(name, _)| name == sheet));
        if let Some(index) = index {
            return Ok((SheetId(index as u32), entries[index].1.clone()));
        }
        let mut catalog = Vec::new();
        let mut names = Vec::new();
        for (name, id) in entries.iter().take(30) {
            catalog.push(json!({ "sheetId": id, "name": name }));
            names.push(format!("{id} ({name})"));
        }
        Err(DocumentToolError {
            code: "UNKNOWN_SHEET".into(),
            message: format!(
                "Unknown sheet {}. Use a sheetId or exact name from xlsx_outline. \
                 Valid sheets: {}.",
                json!(sheet),
                names.join(", ")
            ),
            details: Some(json!({ "sheets": catalog, "total": entries.len() })),
        })
    }
}

fn cell_syntax(address: &str) -> bool {
    let address = address.strip_prefix('$').unwrap_or(address);
    let rest = address.trim_start_matches(|c: char| c.is_ascii_alphabetic());
    let row = rest.strip_prefix('$').unwrap_or(rest);
    (1..=3).contains(&(address.len() - rest.len()))
        && !row.is_empty()
        && !row.starts_with('0')
        && row.bytes().all(|b| b.is_ascii_digit())
}

fn corners(range: &str) -> Result<CellRange> {
    let (first, last) = range.split_once(':').unwrap_or((range, range));
    if !cell_syntax(first) || !cell_syntax(last) {
        return Err(DocumentToolError::new(
            "INVALID_RANGE",
            "Use one A1 cell or a rectangular A1:B2 range, without a sheet prefix.",
        ));
    }
    let invalid = || {
        DocumentToolError::new(
            "INVALID_RANGE",
            "Range must be ordered and inside the Excel grid.",
        )
    };
    let parse = |s: &str| CellRef::parse_a1(&s.to_ascii_uppercase()).map_err(|_| invalid());
    let start = parse(first)?;
    let end = parse(last)?;
    if start.row > end.row || start.col > end.col {
        return Err(invalid());
    }
    Ok(CellRange { start, end })
}

fn capped_extent(cap: Option<u32>, scale: f32) -> f32 {
    let Some(cap) = cap else {
        return f32::INFINITY;
    };
    let mut limit = cap as f32 / scale;
    while limit > 0.0 && (limit * scale).ceil() > cap as f32 {
        limit = limit.next_down();
    }
    limit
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

fn round_up(value: f64) -> f32 {
    let rounded = value as f32;
    if f64::from(rounded) < value {
        rounded.next_up()
    } else {
        rounded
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
    anchor_extent: f32,
    limit: f32,
    offset: impl Fn(u32) -> f32,
) -> Result<(u32, u32, f32, f32)> {
    let widened_start = offset(widened.0);
    let widened_end = offset(widened.1 + 1);
    let anchor_start = offset(anchor.0);
    let anchor_edge =
        f64::from(offset(anchor.1 + 1)).max(f64::from(anchor_start) + f64::from(anchor_extent));
    let origin = round_up((anchor_edge - f64::from(limit)).max(f64::from(widened_start)));
    let full_extent = widened_end - origin;
    let required_extent = round_up(anchor_edge - f64::from(origin));
    let extent = full_extent.min(limit).max(required_extent);
    if origin > anchor_start || extent > limit {
        return Err(Error::InvalidViewport.into());
    }
    let start = if origin == widened_start {
        widened.0
    } else {
        first_index(widened.0, anchor.0, |index| offset(index + 1) > origin)
    };
    let end = if full_extent <= extent {
        widened.1
    } else {
        first_index(anchor.1 + 1, widened.1 + 1, |index| {
            f64::from(offset(index)) >= f64::from(origin) + f64::from(extent)
        }) - 1
    };
    Ok((start, end, origin, extent))
}

struct Plan {
    range: CellRange,
    bounds: Viewport,
    anchor: Viewport,
    scale: f32,
}

fn plan(geometry: &GridGeometry, request: &RenderAround, range: CellRange) -> Result<Plan> {
    let widened = CellRange {
        start: CellRef::new(
            range.start.row.saturating_sub(request.margin.rows),
            range.start.col.saturating_sub(request.margin.cols),
        ),
        end: CellRef::new(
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
    let anchor_bounds = viewport_for_range_with_geometry(geometry, range);
    let anchor_width =
        round_up(f64::from(geometry.col_x(range.end.col + 1)) - f64::from(anchor_bounds.x));
    let anchor_height =
        round_up(f64::from(geometry.row_y(range.end.row + 1)) - f64::from(anchor_bounds.y));
    let scale = scale_to_fit(request.scale, anchor_width, request.max_width);
    let scale = scale_to_fit(scale, anchor_height, request.max_height);
    if !scale.is_finite() || scale <= 0.0 {
        return Err(Error::InvalidScale(scale).into());
    }
    let (top, bottom, y, height) = crop_axis(
        (widened.start.row, widened.end.row),
        (range.start.row, range.end.row),
        anchor_bounds.height,
        capped_extent(request.max_height, scale),
        |row| geometry.row_y(row),
    )?;
    let (left, right, x, width) = crop_axis(
        (widened.start.col, widened.end.col),
        (range.start.col, range.end.col),
        anchor_bounds.width,
        capped_extent(request.max_width, scale),
        |col| geometry.col_x(col),
    )?;
    if width <= 0.0 || height <= 0.0 {
        return Err(DocumentToolError::new(
            "PREVIEW_LIMIT",
            "every row or column of the range is hidden",
        ));
    }
    let bounds = Viewport {
        x,
        y,
        width,
        height,
    };
    Ok(Plan {
        range: CellRange {
            start: CellRef::new(top, left),
            end: CellRef::new(bottom, right),
        },
        bounds,
        anchor: anchor_bounds,
        scale,
    })
}

fn rect(viewport: Viewport) -> Rect {
    Rect {
        x: f64::from(viewport.x),
        y: f64::from(viewport.y),
        width: f64::from(viewport.width),
        height: f64::from(viewport.height),
    }
}

impl XlsxAgentWorkbook {
    /// Renders the committed range with as much of its margin as the caps allow.
    pub fn render_around(&self, request: &RenderAround) -> Result<RenderedArea> {
        let (sheet, id) = self
            .catalog
            .lock()
            .unwrap_or_else(PoisonError::into_inner)
            .resolve(&self.workbook, &request.anchor.sheet)?;
        if self
            .workbook
            .sheet(sheet)?
            .freeze_pane
            .is_some_and(|pane| pane.rows > 0 || pane.cols > 0)
        {
            return Err(DocumentToolError::new(
                "UNSUPPORTED",
                "render_around does not support sheets with frozen panes",
            ));
        }
        if !request.scale.is_finite() || request.scale <= 0.0 {
            return Err(Error::InvalidScale(request.scale).into());
        }
        if request.max_width == Some(0) || request.max_height == Some(0) {
            return Err(Error::InvalidViewport.into());
        }
        let range = corners(&request.anchor.range)?;
        let mut planned = None;
        let rendered = self
            .workbook
            .render_committed_viewport::<DocumentToolError>(sheet, |geometry| {
                let plan = plan(geometry, request, range)?;
                let viewport = (plan.bounds, plan.scale);
                planned = Some(plan);
                Ok(viewport)
            })?;
        let plan = planned.expect("a rendered viewport has a plan");
        let mut warnings = Vec::new();
        if !rendered.substitutions.is_empty() {
            warnings.push("Preview uses substitute fonts.".into());
        }
        Ok(RenderedArea {
            png: rendered.bytes,
            version: self.workbook.version().as_str().to_owned(),
            sheet: id,
            range: plan.range.to_a1(),
            width: rendered.width,
            height: rendered.height,
            warnings,
            bounds: rect(plan.bounds),
            anchor_bounds: vec![rect(plan.anchor)],
            scale: plan.scale,
        })
    }
}
