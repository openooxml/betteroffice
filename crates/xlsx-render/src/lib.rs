//! grid geometry and the target-agnostic display list: turns a workbook
//! viewport into draw commands. never imports canvas, dom, or any raster backend.

mod box_plot;
pub mod chart;
pub mod display_list;
mod fmath;
pub mod geometry;
mod header_footer_layout;
pub mod hit;
pub mod number_format;
mod paginate;
mod picture;
mod print_header_footer;
mod print_layout;
mod print_page;
#[doc(hidden)]
pub mod print_spill;
pub mod region;
mod table_style;
pub mod text_runs;
pub mod wrap;

pub use ooxml_drawingml::GeometryPathCommand;
#[doc(hidden)]
pub use picture::{cell_of as picture_cell, picture_reach};
use std::sync::Arc;
pub use xlsx_model::{PatternType, RunUnderline};

use hashbrown::HashMap;
use ooxml_drawingml::chart::ChartSpace;
use std::collections::BTreeMap;
use std::ops::{Range, RangeInclusive};

use serde::{Deserialize, Serialize};

use xlsx_model::numfmt::{
    DateConventions, FormatConventions, builtin_format_code, format_value,
    format_value_with_separators, renders_output,
};
use xlsx_model::styles::{BorderEdge, BorderStyle, FormatCode, Stylesheet};
use xlsx_model::value::CellValue;
use xlsx_model::workbook::{ColumnDefaults, Hyperlink, Sheet};
use xlsx_model::{
    CellRange, CellRef, DifferentialFormat, Fill, HAlign, MAX_COLS, MAX_ROWS, RichRun, SheetChart,
    SheetId, SheetPicture, Table, VAlign, Workbook,
};

use table_style::SheetTables;

pub use chart::{
    AnchorError, ChartResize, MAX_CHART_OPS_PER_FRAME, MIN_CHART_EXTENT_PX, RenderError,
    ResolvedChartAnchor, chart_regions, moved_chart_anchor, resized_chart_anchor,
    resolve_chart_anchor,
};
pub use display_list::{
    Align, ChartA11yAttrs, ChartRegion, DisplayList, DrawCmd, GridMeta, HyperlinkRegion, ImageCrop,
    ImageTurn, PathStroke, PictureRegion, ReadingOrder, Rect, TextRun, TextRunBaseline, TextValign,
    TextWrap, border_dash, scaled,
};
pub use geometry::{
    GridGeometry, PrintMetrics, autofit_relevant, autofit_row_heights, declared_row_height,
    default_col_width,
};
pub use header_footer_layout::{
    FieldContext, HeaderFooterAnchor, HeaderFooterFrame, HeaderFooterFrames, HeaderFooterLine,
    HeaderFooterMargins, HeaderFooterRaw, HeaderFooterRun, HeaderFooterSet, RunText, Underline,
    header_footer_for_page, parse_header_footer_runs, place_header_footer, resolve_fields,
    section_lines,
};
pub use hit::chart_at_point;
pub use number_format::{NumberFormatLayout, paint_number_format};
pub use paginate::{
    Margins, PageOrder, PaginateError, PaperSize, PrintLayoutInput, PrintPage, PrintScaling,
    paginate, paper_size_for_code, parse_paper_dimension,
};
pub use print_header_footer::{PrintPageHeaderFooter, render_print_header_footer};
pub use print_layout::{select_print_worksheet, with_print_layout_input, worksheet_print_ranges};
#[doc(hidden)]
pub use print_layout::{
    visit_print_drawings, visit_printed_cells, visit_styled_tracks, worksheet_print_ranges_from_a1,
};
#[doc(hidden)]
pub use print_page::{
    PrintHeadings, compose_print_page_with_links, compose_print_page_with_settings, hyperlink_rect,
};
pub use print_page::{PrintPageBands, compose_print_page, paper_size_pixels, track_sizes_pt};
pub use region::{viewport_for_range, viewport_for_used_range, viewport_for_used_range_within};
#[doc(hidden)]
pub use text_runs::wrap_piece_lines;
pub use text_runs::{TextPiece, has_right_to_left, piece_places, run_pieces, wrap_run_lines};

/// The source runs of the text stored in a cell, as UTF-8 byte ranges into
/// it, or `None` when it has none.
pub type CellTextRuns<'r> = dyn Fn(CellRef) -> Option<&'r [RichRun]> + 'r;

/// a scrolled window in pixels; `x`/`y` offset the non-frozen body.
#[derive(Debug, Clone, Copy, PartialEq, Serialize, Deserialize)]
pub struct Viewport {
    pub x: f32,
    pub y: f32,
    pub width: f32,
    pub height: f32,
}

const BACKGROUND_COLOR: &str = "#ffffff";
const GRIDLINE_COLOR: &str = "#d4d4d4";
const TEXT_COLOR: &str = "#000000";
const BORDER_COLOR: &str = "#000000";
const PANE_DIVIDER_COLOR: &str = "#8a8a8a";
const HYPERLINK_COLOR: &str = "#0563c1";
const GRIDLINE_WIDTH: f32 = 1.0;
const PANE_DIVIDER_WIDTH: f32 = 2.0;
const FONT_SIZE_PT: f32 = 11.0;
const TEXT_PAD_PX: f32 = 2.0;
/// Excel's largest indent level.
const MAX_INDENT: u32 = 255;
// rough calibri-like ascent/descent as fractions of the font size.
const ASCENT_RATIO: f32 = 0.7;
const DESCENT_RATIO: f32 = 0.2;

// ghost pair colors, matching the docx revision palette (del struck / ins).
const GHOST_DEL_COLOR: &str = "#c62828";
const GHOST_INS_COLOR: &str = "#2e7d32";
const GHOST_DEL_HIGHLIGHT: &str = "#c628281a";
const GHOST_INS_HIGHLIGHT: &str = "#2e7d321a";
// conservative per-char advance estimate as a fraction of the font size.
const GHOST_CHAR_W_RATIO: f32 = 0.6;
const GHOST_GAP_PX: f32 = 6.0;
const GHOST_MIN_SCALE: f32 = 0.6;
const GHOST_FIT_EPSILON_PX: f32 = 1e-3;

/// Conditional-format effects by `(row, col)`, painted over the cells' own
/// fill, font color, bold and italic.
pub type CellFormats = BTreeMap<(u32, u32), Arc<DifferentialFormat>>;

/// a pending edit rendered as a ghost pair in place of the cell's committed
/// text: `old_text` struck in red, `new_text` in green.
#[derive(Debug, Clone, PartialEq)]
pub struct GhostEdit {
    pub row: u32,
    pub col: u32,
    pub old_text: String,
    pub new_text: String,
    pub alignment_value: CellValue,
}

struct GhostFont {
    size: f32,
    family: Option<Arc<str>>,
    bold: bool,
    italic: bool,
    underline: bool,
    underline_style: Option<RunUnderline>,
}

#[derive(Clone, Copy)]
struct AxisTrack {
    index: u32,
    raw_start: f32,
    /// full track size in sheet px, before the frozen pane or the viewport clips it
    raw_size: f32,
    start: f32,
    end: f32,
    pinned: bool,
}

struct AxisLayout {
    tracks: Vec<AxisTrack>,
    ranges: Vec<Range<u32>>,
    divider: Option<f32>,
    frozen: u32,
    scroll: f32,
    print_extent: Option<f32>,
    truncated: bool,
}

#[derive(Clone, Copy)]
struct AxisSpan {
    raw_start: f32,
    raw_end: f32,
    start: f32,
    end: f32,
}

impl AxisLayout {
    #[allow(clippy::too_many_arguments)]
    fn new<I: Iterator<Item = (u32, u32)>>(
        limit: u32,
        last_sized: Option<u32>,
        frozen: u32,
        scroll: f32,
        extent: f32,
        edge: impl Fn(u32) -> f32,
        at: impl Fn(f32) -> u32,
        hidden: impl Fn(RangeInclusive<u32>) -> I,
        max_tracks: usize,
    ) -> Self {
        let frozen = frozen.min(limit);
        let scroll = if frozen > 0 { scroll.max(0.0) } else { scroll };
        let frozen_extent = edge(frozen);
        let mut tracks = Vec::new();
        let mut truncated = false;
        if frozen > 0 {
            for index in visible_indices(0..frozen, &hidden) {
                let start = edge(index);
                if start >= extent {
                    break;
                }
                if tracks.len() == max_tracks {
                    truncated = true;
                    break;
                }
                tracks.push(AxisTrack {
                    index,
                    raw_start: start,
                    raw_size: edge(index + 1) - start,
                    start,
                    end: edge(index + 1),
                    pinned: true,
                });
            }
        }

        let sheet_extent = edge(limit);
        if let Some(last_sized) = last_sized
            && frozen < limit
            && frozen_extent < extent
            && sheet_extent - scroll > frozen_extent
        {
            let body_extent = extent - frozen_extent;
            let origin = frozen_extent + scroll;
            let end = last_sized.max(frozen);
            let first = at(origin).max(frozen).min(end);
            let last = at((origin + body_extent).min(sheet_extent))
                .max(first)
                .min(end);
            for index in visible_indices(first..last + 1, &hidden) {
                if tracks.len() == max_tracks {
                    truncated = true;
                    break;
                }
                let raw_start = edge(index) - scroll;
                let raw_end = edge(index + 1) - scroll;
                tracks.push(AxisTrack {
                    index,
                    raw_start,
                    raw_size: raw_end - raw_start,
                    start: if frozen > 0 {
                        raw_start.max(frozen_extent)
                    } else {
                        raw_start
                    },
                    end: raw_end,
                    pinned: false,
                });
            }
        }

        let mut ranges: Vec<Range<u32>> = Vec::new();
        for track in &tracks {
            match ranges.last_mut() {
                Some(range) if range.end == track.index => range.end += 1,
                _ => ranges.push(track.index..track.index + 1),
            }
        }
        Self {
            tracks,
            ranges,
            divider: (frozen > 0 && frozen_extent < extent).then_some(frozen_extent),
            frozen,
            scroll,
            print_extent: None,
            truncated,
        }
    }

    fn start(&self) -> u32 {
        self.tracks.first().map_or(0, |track| track.index)
    }

    fn indices(&self) -> Option<Vec<u32>> {
        let start = self.start();
        self.tracks
            .iter()
            .enumerate()
            .any(|(offset, track)| track.index != start + offset as u32)
            .then(|| self.tracks.iter().map(|track| track.index).collect())
    }

    fn offsets(&self) -> Vec<f32> {
        let Some(first) = self.tracks.first() else {
            return Vec::new();
        };
        std::iter::once(first.start)
            .chain(self.tracks.iter().map(|track| track.end))
            .collect()
    }

    /// full track sizes, parallel to `offsets`: independent of scroll and of a
    /// frozen pane clipping the track's leading edge.
    fn sizes(&self) -> Vec<f32> {
        self.tracks.iter().map(|track| track.raw_size).collect()
    }

    fn contains(&self, index: u32) -> bool {
        self.tracks
            .binary_search_by_key(&index, |track| track.index)
            .is_ok()
    }

    fn intersects(&self, start: u32, end: u32) -> bool {
        self.ranges
            .iter()
            .any(|range| range.start <= end && range.end > start)
    }

    fn intersects_sorted(&self, start: u32, end: u32) -> bool {
        let i = self.ranges.partition_point(|range| range.end <= start);
        self.ranges.get(i).is_some_and(|range| range.start <= end)
    }

    fn scrolled_line(&self) -> Option<u32> {
        let i = self.tracks.partition_point(|track| track.pinned);
        let line = self.tracks.get(i)?.index;
        (self.scroll > 0.0 && self.frozen < line).then_some(line)
    }

    fn merge_span(&self, a: u32, b: u32, edge: impl Fn(u32) -> f32) -> Option<(u32, AxisSpan)> {
        let i = self.tracks.partition_point(|t| t.index < a);
        let first = self.tracks.get(i)?.index;
        let mut span = self.span(first, b, &edge)?;
        if first != a {
            let raw = edge(a);
            if a < self.frozen || raw >= edge(first) || raw - self.scroll >= edge(self.frozen) {
                return None;
            }
            span.raw_start = raw - self.scroll;
        }
        (span.end > span.start).then_some((first, span))
    }

    fn span(&self, start: u32, end: u32, edge: impl Fn(u32) -> f32) -> Option<AxisSpan> {
        if let Some(extent) = self.print_extent {
            if !self.intersects(start, end) {
                return None;
            }
            let raw_start = edge(start) - self.scroll;
            let raw_end = edge(end.saturating_add(1)) - self.scroll;
            let start = raw_start.max(0.0);
            let end = raw_end.min(extent);
            return (end > start).then_some(AxisSpan {
                raw_start,
                raw_end,
                start,
                end,
            });
        }
        let first = self.tracks.partition_point(|track| track.index < start);
        let track = *self.tracks.get(first)?;
        if track.index > end || edge(start) != edge(track.index) {
            return None;
        }
        let raw_end = if track.pinned {
            edge(end.saturating_add(1).min(self.frozen))
        } else {
            edge(end.saturating_add(1)) - self.scroll
        };
        Some(AxisSpan {
            raw_start: track.raw_start,
            raw_end,
            start: track.start,
            end: if self.truncated {
                raw_end.min(self.tracks.last()?.end)
            } else {
                raw_end
            },
        })
    }
}

fn visible_indices<I: Iterator<Item = (u32, u32)>>(
    range: Range<u32>,
    hidden: impl FnOnce(RangeInclusive<u32>) -> I,
) -> impl Iterator<Item = u32> {
    let mut next = range.start;
    let end = range.end;
    let spans = (!range.is_empty()).then(|| hidden(range.start..=end - 1));
    spans
        .into_iter()
        .flatten()
        .chain(std::iter::once((end, end)))
        .flat_map(move |(first, last)| {
            let visible = next..first;
            next = last + 1;
            visible
        })
}

fn merge_grid_intervals(
    axis: &AxisLayout,
    start: u32,
    end: u32,
    edge: impl Fn(u32) -> f32,
) -> Vec<(f32, f32)> {
    let split = axis.tracks.partition_point(|track| track.pinned);
    [&axis.tracks[..split], &axis.tracks[split..]]
        .into_iter()
        .filter_map(|tracks| {
            let first = tracks.first()?;
            let last = tracks.last()?;
            if start > last.index || end < first.index {
                return None;
            }
            let scroll = if first.pinned { 0.0 } else { axis.scroll };
            let lower = (edge(start.max(first.index)) - scroll).max(first.start);
            let upper = (edge(end.saturating_add(1).min(last.index + 1)) - scroll).min(last.end);
            (upper > lower).then_some((lower, upper))
        })
        .collect()
}

fn emit_grid_segments(
    merges: &[CellRange],
    geometry: &GridGeometry,
    rows: &AxisLayout,
    cols: &AxisLayout,
    print: Option<&PrintMetrics>,
    color: Arc<str>,
) -> Vec<DrawCmd> {
    if (rows.tracks.is_empty()
        && geometry.row_y(MAX_ROWS) - rows.scroll <= geometry.row_y(rows.frozen))
        || (cols.tracks.is_empty()
            && geometry.col_x(MAX_COLS) - cols.scroll <= geometry.col_x(cols.frozen))
    {
        return Vec::new();
    }
    let merges: Vec<_> = merges
        .iter()
        .filter(|range| {
            rows.intersects(range.start.row, range.end.row)
                && cols.intersects(range.start.col, range.end.col)
        })
        .collect();
    let offset = print.map_or(0.0, |metrics| 48.0 / metrics.dpi);
    let width = print.map_or(GRIDLINE_WIDTH, |metrics| 96.0 / metrics.dpi);
    let mut commands = Vec::new();
    for vertical in [true, false] {
        let (axis, across) = if vertical { (cols, rows) } else { (rows, cols) };
        let axis_edge = |index| {
            if vertical {
                geometry.col_x(index)
            } else {
                geometry.row_y(index)
            }
        };
        let across_edge = |index| {
            if vertical {
                geometry.row_y(index)
            } else {
                geometry.col_x(index)
            }
        };
        let Some(first) = axis.tracks.first() else {
            continue;
        };
        let boundaries: Vec<_> = std::iter::once((first.index, first.start, first.pinned))
            .chain(
                axis.tracks
                    .iter()
                    .map(|track| (track.index + 1, track.end, track.pinned)),
            )
            .collect();
        let mut blocked: HashMap<u32, Vec<(f32, f32)>> = HashMap::new();
        for range in &merges {
            let (start, end, across_start, across_end) = if vertical {
                (
                    range.start.col,
                    range.end.col,
                    range.start.row,
                    range.end.row,
                )
            } else {
                (
                    range.start.row,
                    range.end.row,
                    range.start.col,
                    range.end.col,
                )
            };
            let intervals = merge_grid_intervals(across, across_start, across_end, across_edge);
            if intervals.is_empty() {
                continue;
            }
            let first = boundaries.partition_point(|&(index, _, _)| index <= start);
            let last = boundaries.partition_point(|&(index, _, _)| index <= end);
            if first >= last {
                continue;
            }
            let lower = axis_edge(start);
            let upper = axis_edge(end.saturating_add(1));
            for &(index, position, pinned) in &boundaries[first..last] {
                let scroll = if pinned { 0.0 } else { axis.scroll };
                let position = position + offset;
                let lower = lower - scroll + offset;
                let upper = upper - scroll + offset;
                if !(lower < position && position < upper) {
                    continue;
                }
                blocked
                    .entry(index)
                    .or_default()
                    .extend_from_slice(&intervals);
            }
        }
        for intervals in blocked.values_mut() {
            intervals.sort_unstable_by(|a, b| a.0.total_cmp(&b.0));
            let mut merged: Vec<(f32, f32)> = Vec::new();
            for &(lower, upper) in intervals.iter() {
                if let Some(last) = merged.last_mut()
                    && lower <= last.1
                {
                    last.1 = last.1.max(upper);
                } else {
                    merged.push((lower, upper));
                }
            }
            *intervals = merged;
        }
        let start = across.tracks.first().map_or(0.0, |track| track.start);
        let end = across.tracks.last().map_or(0.0, |track| track.end);
        for (index, position, _) in boundaries {
            let mut emit = |start: f32, end: f32| {
                let (x1, y1, x2, y2) = if vertical {
                    (position, start, position, end)
                } else {
                    (start, position, end, position)
                };
                commands.push(DrawCmd::Line {
                    x1: x1 + offset,
                    y1: y1 + offset,
                    x2: x2 + offset,
                    y2: y2 + offset,
                    width,
                    color: color.clone(),
                    style: None,
                    rail: None,
                    clip: None,
                });
            };
            let Some(intervals) = blocked.get(&index) else {
                emit(start, end);
                continue;
            };
            let mut cursor = start;
            for &(lower, upper) in intervals {
                if lower >= end {
                    break;
                }
                if upper > cursor {
                    if lower > cursor {
                        emit(cursor, lower);
                    }
                    cursor = cursor.max(upper);
                }
            }
            if cursor < end {
                emit(cursor, end);
            }
        }
    }
    commands
}

fn viewport_axes(
    sheet: &Sheet,
    viewport: &Viewport,
    geometry: &GridGeometry,
    print: bool,
    max_cells: Option<u64>,
) -> (AxisLayout, AxisLayout, u32, u32) {
    let (frozen_rows, frozen_cols) = if print {
        (0, 0)
    } else {
        sheet
            .freeze_pane
            .map_or((0, 0), |pane| (pane.rows, pane.cols))
    };
    let cols_axis = |extent: f32| {
        AxisLayout::new(
            MAX_COLS,
            geometry.last_col_with_width(),
            frozen_cols,
            viewport.x,
            extent,
            |col| geometry.col_x(col),
            |x| geometry.col_at_x(x),
            |cols| sheet.hidden_col_spans(cols),
            usize::MAX,
        )
    };
    let mut cols = cols_axis(viewport.width);
    let cols_off_grid = cols.tracks.is_empty()
        && geometry.col_x(MAX_COLS) - cols.scroll <= geometry.col_x(cols.frozen);
    let mut rows = AxisLayout::new(
        MAX_ROWS,
        geometry.last_row_with_height(),
        frozen_rows,
        viewport.y,
        if cols_off_grid { 0.0 } else { viewport.height },
        |row| geometry.row_y(row),
        |y| geometry.row_at_y(y),
        |rows| sheet.hidden_row_spans(rows),
        max_cells.map_or(usize::MAX, |limit| {
            (limit / cols.tracks.len().max(1) as u64) as usize
        }),
    );
    if rows.tracks.is_empty()
        && geometry.row_y(MAX_ROWS) - rows.scroll <= geometry.row_y(rows.frozen)
    {
        cols = cols_axis(0.0);
    }
    if print {
        rows.print_extent = Some(viewport.height);
        cols.print_extent = Some(viewport.width);
    }
    (rows, cols, frozen_rows, frozen_cols)
}

pub fn visible_merged_ranges_with_geometry(
    sheet: &Sheet,
    viewport: &Viewport,
    geometry: &GridGeometry,
    max_cells: Option<u64>,
) -> Vec<CellRange> {
    let (rows, cols, _, _) = viewport_axes(sheet, viewport, geometry, false, max_cells);
    sheet
        .merges
        .iter()
        .copied()
        .filter(|range| {
            rows.intersects(range.start.row, range.end.row)
                && cols.intersects(range.start.col, range.end.col)
        })
        .collect()
}

fn viewport_for_axes(viewport: &Viewport, rows: &AxisLayout) -> Viewport {
    Viewport {
        height: if rows.truncated {
            rows.tracks.last().map_or(0.0, |track| track.end)
        } else {
            viewport.height
        },
        ..*viewport
    }
}

#[doc(hidden)]
pub fn display_viewport_with_geometry(
    sheet: &Sheet,
    viewport: &Viewport,
    geometry: &GridGeometry,
    max_cells: u64,
) -> Viewport {
    let (rows, _, _, _) = viewport_axes(sheet, viewport, geometry, false, Some(max_cells));
    viewport_for_axes(viewport, &rows)
}

#[derive(Clone, Copy)]
struct CellBox {
    x: f32,
    y: f32,
    w: f32,
    h: f32,
    /// the height of the whole row or merged area, also where a frozen pane
    /// cuts `h`.
    whole_h: f32,
    clip: Rect,
}

/// Builds a display list for one worksheet viewport, with every chart drawn as
/// a placeholder because no chart source is supplied.
pub fn build_display_list(
    wb: &Workbook,
    sheet: SheetId,
    viewport: &Viewport,
) -> Result<DisplayList, RenderError> {
    build_display_list_with_ghosts(wb, sheet, viewport, &[])
}

/// [`build_display_list`] with the source runs of each cell's text: a cell
/// that paints its stored text as it is paints its runs.
pub fn build_display_list_with_text_runs(
    wb: &Workbook,
    sheet: SheetId,
    viewport: &Viewport,
    text_runs: Option<&CellTextRuns<'_>>,
) -> Result<DisplayList, RenderError> {
    build_frame_with_text_runs(
        wb,
        sheet,
        viewport,
        &[],
        &[],
        |chart| {
            Err::<ChartSpace, _>(RenderError::ChartSourceUnavailable {
                part: chart.part.clone(),
            })
        },
        None,
        text_runs,
    )
}

/// Builds a chart-placeholder display list with pending edit ghosts.
pub fn build_display_list_with_ghosts(
    wb: &Workbook,
    sheet: SheetId,
    viewport: &Viewport,
    ghosts: &[GhostEdit],
) -> Result<DisplayList, RenderError> {
    build_display_list_with_charts_and_ghosts(wb, sheet, viewport, ghosts, |chart| {
        Err::<ChartSpace, _>(RenderError::ChartSourceUnavailable {
            part: chart.part.clone(),
        })
    })
}

/// Builds a display list using a lazy chart-part resolver.
pub fn build_display_list_with_charts<F, R>(
    wb: &Workbook,
    sheet: SheetId,
    viewport: &Viewport,
    resolver: F,
) -> Result<DisplayList, RenderError>
where
    F: FnMut(&SheetChart) -> Result<R, RenderError>,
    R: Into<Arc<ChartSpace>>,
{
    build_display_list_with_charts_and_ghosts(wb, sheet, viewport, &[], resolver)
}

/// Builds a display list with charts and pending edit ghosts.
pub fn build_display_list_with_charts_and_ghosts<F, R>(
    wb: &Workbook,
    sheet: SheetId,
    viewport: &Viewport,
    ghosts: &[GhostEdit],
    resolver: F,
) -> Result<DisplayList, RenderError>
where
    F: FnMut(&SheetChart) -> Result<R, RenderError>,
    R: Into<Arc<ChartSpace>>,
{
    build_frame(wb, sheet, viewport, ghosts, &[], resolver, None)
}

#[doc(hidden)]
#[allow(clippy::too_many_arguments)]
pub fn build_display_list_with_geometry<F, R>(
    wb: &Workbook,
    sheet: SheetId,
    viewport: &Viewport,
    ghosts: &[GhostEdit],
    geometry: &GridGeometry,
    max_cells: Option<u64>,
    pictures: &[SheetPicture],
    resolver: F,
) -> Result<DisplayList, RenderError>
where
    F: FnMut(&SheetChart) -> Result<R, RenderError>,
    R: Into<Arc<ChartSpace>>,
{
    build_display_list_with_geometry_and_formats(
        wb,
        sheet,
        viewport,
        ghosts,
        geometry,
        max_cells,
        pictures,
        None,
        resolver,
        |_, _| CellFormats::new(),
    )
}

/// [`build_display_list_with_geometry`] with the source runs of each cell's
/// text.
#[doc(hidden)]
#[allow(clippy::too_many_arguments)]
pub fn build_display_list_with_geometry_and_text_runs<F, R>(
    wb: &Workbook,
    sheet: SheetId,
    viewport: &Viewport,
    ghosts: &[GhostEdit],
    geometry: &GridGeometry,
    max_cells: Option<u64>,
    pictures: &[SheetPicture],
    text_runs: Option<&CellTextRuns<'_>>,
    resolver: F,
) -> Result<DisplayList, RenderError>
where
    F: FnMut(&SheetChart) -> Result<R, RenderError>,
    R: Into<Arc<ChartSpace>>,
{
    build_display_list_with_geometry_and_formats(
        wb,
        sheet,
        viewport,
        ghosts,
        geometry,
        max_cells,
        pictures,
        text_runs,
        resolver,
        |_, _| CellFormats::new(),
    )
}

/// [`build_display_list_with_geometry_and_text_runs`] whose `formats`
/// receives the visible row and column ranges and returns the
/// conditional-format effects of the cells inside them.
#[doc(hidden)]
#[allow(clippy::too_many_arguments)]
pub fn build_display_list_with_geometry_and_formats<F, R>(
    wb: &Workbook,
    sheet: SheetId,
    viewport: &Viewport,
    ghosts: &[GhostEdit],
    geometry: &GridGeometry,
    max_cells: Option<u64>,
    pictures: &[SheetPicture],
    text_runs: Option<&CellTextRuns<'_>>,
    resolver: F,
    formats: impl FnOnce(&[Range<u32>], &[Range<u32>]) -> CellFormats,
) -> Result<DisplayList, RenderError>
where
    F: FnMut(&SheetChart) -> Result<R, RenderError>,
    R: Into<Arc<ChartSpace>>,
{
    build_frame_with_geometry(
        wb,
        sheet,
        viewport,
        ghosts,
        pictures,
        resolver,
        None,
        Some(geometry),
        max_cells,
        text_runs,
        &FormatConventions::default(),
        formats,
    )
}

/// [`build_print_display_list_with_charts`] with the source runs of each
/// cell's text.
#[allow(clippy::too_many_arguments)]
pub fn build_print_display_list_with_text_runs<F, R>(
    wb: &Workbook,
    sheet: SheetId,
    viewport: &Viewport,
    metrics: &PrintMetrics,
    gridlines: bool,
    pictures: &[SheetPicture],
    text_runs: Option<&CellTextRuns<'_>>,
    resolver: F,
) -> Result<DisplayList, RenderError>
where
    F: FnMut(&SheetChart) -> Result<R, RenderError>,
    R: Into<Arc<ChartSpace>>,
{
    build_frame_with_text_runs(
        wb,
        sheet,
        viewport,
        &[],
        pictures,
        resolver,
        Some((metrics, gridlines)),
        text_runs,
    )
}

pub fn build_print_display_list_with_charts<F, R>(
    wb: &Workbook,
    sheet: SheetId,
    viewport: &Viewport,
    metrics: &PrintMetrics,
    gridlines: bool,
    pictures: &[SheetPicture],
    resolver: F,
) -> Result<DisplayList, RenderError>
where
    F: FnMut(&SheetChart) -> Result<R, RenderError>,
    R: Into<Arc<ChartSpace>>,
{
    build_print_display_list_with_text_runs(
        wb, sheet, viewport, metrics, gridlines, pictures, None, resolver,
    )
}

#[doc(hidden)]
#[allow(clippy::too_many_arguments)]
pub fn build_print_display_list_with_geometry<F, R>(
    wb: &Workbook,
    sheet: SheetId,
    viewport: &Viewport,
    geometry: &GridGeometry,
    metrics: &PrintMetrics,
    gridlines: bool,
    pictures: &[SheetPicture],
    text_runs: Option<&CellTextRuns<'_>>,
    resolver: F,
) -> Result<DisplayList, RenderError>
where
    F: FnMut(&SheetChart) -> Result<R, RenderError>,
    R: Into<Arc<ChartSpace>>,
{
    build_print_range_with_geometry(
        wb,
        sheet,
        viewport,
        geometry,
        metrics,
        gridlines,
        true,
        pictures,
        text_runs,
        resolver,
        |_, _| CellFormats::new(),
    )
}

#[doc(hidden)]
#[allow(clippy::too_many_arguments)]
pub fn build_print_range_with_geometry<F, R>(
    wb: &Workbook,
    sheet: SheetId,
    viewport: &Viewport,
    geometry: &GridGeometry,
    metrics: &PrintMetrics,
    gridlines: bool,
    include_hidden_spans: bool,
    pictures: &[SheetPicture],
    text_runs: Option<&CellTextRuns<'_>>,
    resolver: F,
    formats: impl FnOnce(&[Range<u32>], &[Range<u32>]) -> CellFormats,
) -> Result<DisplayList, RenderError>
where
    F: FnMut(&SheetChart) -> Result<R, RenderError>,
    R: Into<Arc<ChartSpace>>,
{
    build_print_range_with_setup(
        wb,
        sheet,
        viewport,
        geometry,
        metrics,
        gridlines,
        include_hidden_spans,
        None,
        pictures,
        text_runs,
        resolver,
        formats,
    )
}

#[doc(hidden)]
#[allow(clippy::too_many_arguments)]
pub fn build_print_range_with_setup<F, R>(
    wb: &Workbook,
    sheet: SheetId,
    viewport: &Viewport,
    geometry: &GridGeometry,
    metrics: &PrintMetrics,
    gridlines: bool,
    include_hidden_spans: bool,
    setup: Option<&xlsx_parse::SheetPageSetup>,
    pictures: &[SheetPicture],
    text_runs: Option<&CellTextRuns<'_>>,
    resolver: F,
    formats: impl FnOnce(&[Range<u32>], &[Range<u32>]) -> CellFormats,
) -> Result<DisplayList, RenderError>
where
    F: FnMut(&SheetChart) -> Result<R, RenderError>,
    R: Into<Arc<ChartSpace>>,
{
    print_spill::build_range(
        wb,
        sheet,
        viewport,
        geometry,
        metrics,
        gridlines,
        include_hidden_spans,
        setup,
        pictures,
        text_runs,
        &mut print_spill::Band::default(),
        resolver,
        formats,
    )
}

fn build_frame<F, R>(
    wb: &Workbook,
    sheet: SheetId,
    viewport: &Viewport,
    ghosts: &[GhostEdit],
    pictures: &[SheetPicture],
    resolver: F,
    print: Option<(&PrintMetrics, bool)>,
) -> Result<DisplayList, RenderError>
where
    F: FnMut(&SheetChart) -> Result<R, RenderError>,
    R: Into<Arc<ChartSpace>>,
{
    build_frame_with_text_runs(wb, sheet, viewport, ghosts, pictures, resolver, print, None)
}

#[allow(clippy::too_many_arguments)]
fn build_frame_with_text_runs<F, R>(
    wb: &Workbook,
    sheet: SheetId,
    viewport: &Viewport,
    ghosts: &[GhostEdit],
    pictures: &[SheetPicture],
    resolver: F,
    print: Option<(&PrintMetrics, bool)>,
    text_runs: Option<&CellTextRuns<'_>>,
) -> Result<DisplayList, RenderError>
where
    F: FnMut(&SheetChart) -> Result<R, RenderError>,
    R: Into<Arc<ChartSpace>>,
{
    build_frame_with_geometry(
        wb,
        sheet,
        viewport,
        ghosts,
        pictures,
        resolver,
        print,
        None,
        None,
        text_runs,
        &FormatConventions::default(),
        |_, _| CellFormats::new(),
    )
}

#[allow(clippy::too_many_arguments)]
#[doc(hidden)]
pub fn build_frame_with_geometry<F, R>(
    wb: &Workbook,
    sheet: SheetId,
    viewport: &Viewport,
    ghosts: &[GhostEdit],
    pictures: &[SheetPicture],
    resolver: F,
    print: Option<(&PrintMetrics, bool)>,
    geometry: Option<&GridGeometry>,
    max_cells: Option<u64>,
    text_runs: Option<&CellTextRuns<'_>>,
    conventions: &FormatConventions,
    formats: impl FnOnce(&[Range<u32>], &[Range<u32>]) -> CellFormats,
) -> Result<DisplayList, RenderError>
where
    F: FnMut(&SheetChart) -> Result<R, RenderError>,
    R: Into<Arc<ChartSpace>>,
{
    render_frame(
        wb,
        sheet,
        viewport,
        ghosts,
        pictures,
        resolver,
        print,
        None,
        geometry,
        true,
        max_cells,
        text_runs,
        conventions,
        &mut print_spill::Band::default(),
        formats,
    )
}

#[allow(clippy::too_many_arguments)]
fn render_frame<F, R>(
    wb: &Workbook,
    sheet: SheetId,
    viewport: &Viewport,
    ghosts: &[GhostEdit],
    pictures: &[SheetPicture],
    mut resolver: F,
    print: Option<(&PrintMetrics, bool)>,
    setup: Option<&xlsx_parse::SheetPageSetup>,
    geometry: Option<&GridGeometry>,
    include_hidden_spans: bool,
    max_cells: Option<u64>,
    text_runs: Option<&CellTextRuns<'_>>,
    conventions: &FormatConventions,
    band: &mut print_spill::Band<'_>,
    formats: impl FnOnce(&[Range<u32>], &[Range<u32>]) -> CellFormats,
) -> Result<DisplayList, RenderError>
where
    F: FnMut(&SheetChart) -> Result<R, RenderError>,
    R: Into<Arc<ChartSpace>>,
{
    let background_color: Arc<str> = BACKGROUND_COLOR.into();
    let mut commands = Vec::new();

    commands.push(DrawCmd::FillRect {
        x: 0.0,
        y: 0.0,
        w: viewport.width,
        h: viewport.height,
        color: background_color.clone(),
        clip: None,
    });

    let Some(sheet_ref) = wb.sheet(sheet) else {
        return Ok(DisplayList {
            width: viewport.width,
            height: viewport.height,
            commands,
            grid: GridMeta::default(),
            hyperlinks: Vec::new(),
            charts: Vec::new(),
            pictures: Vec::new(),
            truncated: false,
        });
    };

    let styles = &wb.styles;
    let labels = CellLabels::new(wb, conventions, print.map(|(metrics, _)| metrics));
    let gridline_color: Arc<str> = if print.is_some() {
        TEXT_COLOR
    } else {
        GRIDLINE_COLOR
    }
    .into();
    let pane_divider_color: Arc<str> = PANE_DIVIDER_COLOR.into();
    let mut fx = FrameStyles::new(styles, sheet_ref, &wb.tables, sheet, conventions);
    let computed;
    let geom = match geometry {
        Some(geom) => geom,
        None => {
            computed = print.map_or_else(
                || GridGeometry::new(sheet_ref, styles),
                |(metrics, _)| GridGeometry::for_print(sheet_ref, styles, metrics),
            );
            &computed
        }
    };
    let (rows, cols, frozen_rows, frozen_cols) =
        viewport_axes(sheet_ref, viewport, geom, print.is_some(), max_cells);
    let paint_viewport = viewport_for_axes(viewport, &rows);
    let mut formats = formats(&rows.ranges, &cols.ranges);

    let mut grid = GridMeta {
        start_row: rows.start(),
        start_col: cols.start(),
        frozen_rows: (rows.frozen > 0).then_some(rows.frozen),
        frozen_cols: (cols.frozen > 0).then_some(cols.frozen),
        divider_x: cols.divider,
        divider_y: rows.divider,
        row_indices: rows.indices(),
        col_indices: cols.indices(),
        row_offsets: rows.offsets(),
        col_offsets: cols.offsets(),
        row_sizes: rows.sizes(),
        col_sizes: cols.sizes(),
        ..GridMeta::default()
    };
    if include_hidden_spans {
        grid.hidden_row_spans = sheet_ref.hidden_row_spans(0..=MAX_ROWS - 1).collect();
        grid.hidden_col_spans = sheet_ref.hidden_col_spans(0..=MAX_COLS - 1).collect();
    }
    let row_hint = match (rows.ranges.first(), rows.ranges.last()) {
        (Some(first), Some(last)) => first.start..=last.end.saturating_sub(1),
        _ => RangeInclusive::new(1, 0),
    };
    let mut merge_index = MergeIndex::new(&sheet_ref.merges, row_hint);
    if print.is_none() && !sheet_ref.merges.is_empty() && (rows.scroll > 0.0 || cols.scroll > 0.0) {
        merge_index.index_scrolled(sheet_ref, geom, &rows, &cols, &mut fx, ghosts);
    }
    let mut hyperlinks = Vec::new();
    for link in &sheet_ref.hyperlinks {
        let at = link.range.start;
        let region = |range: CellRange| HyperlinkRegion {
            top: range.start.row,
            left: range.start.col,
            bottom: range.end.row,
            right: range.end.col,
            external_target: link.external_target.clone(),
            location: link.location.clone(),
            tooltip: link.tooltip.clone(),
        };
        if let Some(&(merge, _, _)) = merge_index.scrolled_at(at)
            && !link.range.contains(merge.end)
        {
            hyperlinks.push(region(merge));
            if merge.contains(link.range.end) {
                continue;
            }
        }
        if rows.intersects(at.row, link.range.end.row)
            && cols.intersects(at.col, link.range.end.col)
        {
            hyperlinks.push(region(link.range));
        }
    }
    let link_index = HyperlinkIndex::new(&sheet_ref.hyperlinks);
    let mut anchors = visible_anchors(sheet_ref, &rows, &cols, &merge_index);
    for merge in &sheet_ref.merges {
        if (print.is_some()
            || sheet_ref.row_hidden(merge.start.row)
            || sheet_ref.col_hidden(merge.start.col))
            && rows.intersects(merge.start.row, merge.end.row)
            && cols.intersects(merge.start.col, merge.end.col)
            && let Some(cell) = sheet_ref.cell(merge.start)
        {
            anchors.push((merge.start, cell));
        }
    }
    for (key, (merge, _, _)) in &merge_index.scrolled {
        formats.remove(key);
        if let Some(cell) = sheet_ref.cell(merge.start) {
            anchors.push((merge.start, cell));
        }
    }
    anchors.sort_unstable_by_key(|(at, _)| (at.row, at.col));
    anchors.dedup_by_key(|(at, _)| (at.row, at.col));
    if print.is_some() {
        anchors.retain(|(at, _)| {
            geom.row_y(at.row) < viewport.y + viewport.height
                && geom.col_x(at.col) < viewport.x + viewport.width
        });
    }
    let changed_ghost_cells: std::collections::HashSet<(u32, u32)> = ghosts
        .iter()
        .filter(|g| g.old_text != g.new_text)
        .map(|g| (g.row, g.col))
        .collect();

    let gridlines = print.map_or(!sheet_ref.format.hide_gridlines, |(_, gridlines)| gridlines);
    let grid_commands = if !gridlines {
        Vec::new()
    } else {
        emit_grid_segments(
            &sheet_ref.merges,
            geom,
            &rows,
            &cols,
            print.map(|(metrics, _)| metrics),
            gridline_color,
        )
    };

    if let Some((metrics, gridlines)) = print {
        if gridlines {
            commands.extend(grid_commands.iter().cloned());
        }
        for merge in &sheet_ref.merges {
            if let Some(cell_box) = cell_box(geom, &rows, &cols, &merge_index, merge.start) {
                let inset = 96.0 / metrics.dpi / 2.0;
                commands.push(DrawCmd::FillRect {
                    x: cell_box.x + inset,
                    y: cell_box.y + inset,
                    w: (cell_box.w - 2.0 * inset).max(0.0),
                    h: (cell_box.h - 2.0 * inset).max(0.0),
                    color: background_color.clone(),
                    clip: Some(cell_box.clip),
                });
            }
        }
    }

    emit_inherited_fills(
        &mut commands,
        sheet_ref,
        &mut fx,
        &rows,
        &cols,
        &merge_index,
        geom,
    );

    let anchor_xfs: Vec<Arc<ResolvedXf>> = anchors
        .iter()
        .map(|&(at, _)| fx.xf_at(at).clone())
        .collect();
    for (&(at, _), xf) in anchors.iter().zip(&anchor_xfs) {
        let Some(fill) = &xf.fill else {
            continue;
        };
        let Some(cell_box) = cell_box(geom, &rows, &cols, &merge_index, at) else {
            continue;
        };
        let clip = cell_box.clip;
        let origin = (
            if at.col < cols.frozen {
                0.0
            } else {
                -cols.scroll
            },
            if at.row < rows.frozen {
                0.0
            } else {
                -rows.scroll
            },
        );
        commands.push(fill.command(clip, origin));
    }

    for (&(row, col), format) in &formats {
        let at = CellRef::new(row, col);
        if let Some(fill) = &format.fill
            && merge_index
                .covering(at)
                .is_none_or(|merge| merge.start == at)
            && let Some(cell_box) = cell_box(geom, &rows, &cols, &merge_index, at)
        {
            commands.push(DrawCmd::FillRect {
                x: cell_box.clip.x,
                y: cell_box.clip.y,
                w: cell_box.clip.w,
                h: cell_box.clip.h,
                color: fill.as_str().into(),
                clip: None,
            });
        }
    }

    if print.is_none() {
        commands.extend(grid_commands);
    }
    if let Some((metrics, true)) = print {
        let width = 96.0 / metrics.dpi;
        let offset = width / 2.0;
        for (x1, y1, x2, y2) in [
            (offset, offset, viewport.width + offset, offset),
            (offset, offset, offset, viewport.height + offset),
            (
                offset,
                viewport.height + offset,
                viewport.width + offset,
                viewport.height + offset,
            ),
            (
                viewport.width + offset,
                offset,
                viewport.width + offset,
                viewport.height + offset,
            ),
        ] {
            commands.push(DrawCmd::Line {
                x1,
                y1,
                x2,
                y2,
                width,
                color: labels.text_color.clone(),
                style: None,
                rail: None,
                clip: None,
            });
        }
    }

    let draft = setup.is_some_and(|setup| setup.draft);
    if !draft {
        emit_inherited_borders(
            &mut commands,
            sheet_ref,
            &mut fx,
            &rows,
            &cols,
            &merge_index,
            geom,
        );
        for (&(at, _), xf) in anchors.iter().zip(&anchor_xfs) {
            let Some(border) = &xf.border else {
                continue;
            };
            emit_borders(
                &mut commands,
                geom,
                &rows,
                &cols,
                &merge_index,
                &mut fx,
                at,
                border,
            );
        }
    }

    let error_text = match setup.and_then(|setup| setup.errors.as_deref()) {
        Some("blank") => Some(""),
        Some("dash") => Some("--"),
        Some("NA") => Some("#N/A"),
        _ => None,
    };
    let picture_cells = picture::picture_cells(pictures);
    for (&(at, cell), xf) in anchors.iter().zip(&anchor_xfs) {
        if changed_ghost_cells.contains(&(at.row, at.col)) || picture_cells.contains(&at) {
            continue;
        }
        let mut bx = None;
        let Some(mut command) = labels.command(
            at,
            cell,
            xf,
            || {
                bx = cell_box(geom, &rows, &cols, &merge_index, at);
                bx
            },
            link_index.at(at),
            formats.get(&(at.row, at.col)).map(AsRef::as_ref),
            text_runs,
            error_text,
        ) else {
            continue;
        };
        if let DrawCmd::Text {
            clip,
            align,
            rotation_deg: None,
            stacked: false,
            ..
        } = &mut command
            && let Some(bx) = bx
            && merge_index.scrolled_at(at).is_none()
        {
            *clip = spill_clip(
                geom,
                &cols,
                sheet_ref,
                &link_index,
                &merge_index,
                &mut fx,
                wb.date_system,
                at,
                cell,
                *align,
                bx,
            );
        }
        if !band.edges.is_empty() {
            band.record(at, commands.len());
        }
        commands.push(command);
    }

    for spill in std::mem::take(&mut band.continuations) {
        if let Some(command) = spill.in_viewport(geom, viewport) {
            band.record(spill.at, commands.len());
            commands.push(command);
        }
    }

    for link in &sheet_ref.hyperlinks {
        let at = link.range.start;
        if sheet_ref.cell(at).is_some()
            || (print.is_none()
                && (!rows.contains(at.row) || !cols.contains(at.col))
                && merge_index.scrolled_at(at).is_none())
        {
            continue;
        }
        let Some(text) = link.display.as_ref().filter(|display| !display.is_empty()) else {
            continue;
        };
        let Some(cell_box) = cell_box(geom, &rows, &cols, &merge_index, at) else {
            continue;
        };
        let size = print.map_or(FONT_SIZE_PT, |(m, _)| m.font_size_pt);
        commands.push(DrawCmd::Text {
            x: cell_box.x + print.map_or(TEXT_PAD_PX, |(m, _)| 3.0 * 96.0 / m.dpi),
            y: text_baseline(cell_box, size, None, print.map(|(m, _)| m)),
            text: text.as_str().into(),
            font_size: size,
            color: labels.hyperlink_color.clone(),
            clip: cell_box.clip,
            align: Align::Left,
            bold: false,
            italic: false,
            underline: true,
            underline_style: None,
            strike: false,
            highlight: None,
            dashed_underline: false,
            font_family: Some(labels.fallback_font_family.clone()),
            number_format: None,
            ghost: false,
            chart: false,
            rotation_deg: None,
            rotation_box: None,
            rotation_valign: None,
            stacked: false,
            rtl: false,
            reading_order: None,
            explicit_align: false,
            wrap: None,
            runs: Vec::new(),
        });
    }

    for ghost in ghosts {
        let at = CellRef::new(ghost.row, ghost.col);
        if (!rows.contains(ghost.row) || !cols.contains(ghost.col))
            && merge_index.scrolled_at(at).is_none()
        {
            continue;
        }
        let xf = fx.xf_at(at).clone();
        let font = xf.font.as_ref();
        let font = GhostFont {
            size: font
                .and_then(|font| font.size_pt)
                .map(|size| size as f32)
                .unwrap_or(FONT_SIZE_PT),
            family: font.and_then(|font| font.family.clone()),
            bold: font.is_some_and(|font| font.bold),
            italic: font.is_some_and(|font| font.italic),
            underline: font.is_some_and(|font| font.underline),
            underline_style: font.and_then(|font| font.underline_style),
        };
        let Some(bx) = cell_box(geom, &rows, &cols, &merge_index, at) else {
            continue;
        };
        let align = resolve_align(&xf, &ghost.alignment_value);
        emit_ghost(&mut commands, ghost, bx, font, align);
    }

    if setup.is_some_and(|setup| setup.black_and_white) {
        let before = commands.len();
        print_monochrome(&mut commands);
        let removed = before - commands.len();
        for (index, _) in &mut band.cuts {
            *index -= removed;
        }
    }
    let mut charts = Vec::new();
    let mut pictures =
        picture::PictureLayer::new(pictures, geom, &paint_viewport, frozen_rows, frozen_cols);
    // A picture in a cell is its value: draft quality leaves out what lies over the cells.
    pictures.paint_cells(&changed_ghost_cells, &mut commands);
    let mut picture_regions = Vec::new();
    if !draft {
        chart::render_charts(
            sheet_ref,
            geom,
            &paint_viewport,
            frozen_rows,
            frozen_cols,
            &mut commands,
            &mut charts,
            &mut resolver,
            &mut |chart, commands| pictures.paint_below(chart, commands),
        )?;
        picture_regions = pictures.paint_rest(&mut charts, &mut commands);
    }

    if let Some(x) = cols.divider {
        commands.push(DrawCmd::Line {
            x1: x,
            y1: 0.0,
            x2: x,
            y2: paint_viewport.height,
            width: PANE_DIVIDER_WIDTH,
            color: pane_divider_color.clone(),
            style: None,
            rail: None,
            clip: None,
        });
    }
    if let Some(y) = rows.divider.filter(|y| *y < paint_viewport.height) {
        commands.push(DrawCmd::Line {
            x1: 0.0,
            y1: y,
            x2: viewport.width,
            y2: y,
            width: PANE_DIVIDER_WIDTH,
            color: pane_divider_color.clone(),
            style: None,
            rail: None,
            clip: None,
        });
    }

    Ok(DisplayList {
        width: viewport.width,
        height: viewport.height,
        commands,
        grid,
        hyperlinks,
        charts,
        pictures: picture_regions,
        truncated: rows.truncated,
    })
}

fn print_monochrome(commands: &mut Vec<DrawCmd>) {
    let black: Arc<str> = TEXT_COLOR.into();
    commands.retain_mut(|command| {
        match command {
            DrawCmd::FillRect { .. } | DrawCmd::PatternFill { .. } => return false,
            DrawCmd::Line { color, .. } => *color = black.clone(),
            DrawCmd::Text { color, runs, .. } => {
                *color = black.clone();
                for run in runs {
                    run.color = None;
                }
            }
            _ => {}
        }
        true
    });
}

/// paint one pending edit inside a cell box.
fn emit_ghost(
    commands: &mut Vec<DrawCmd>,
    ghost: &GhostEdit,
    cell_box: CellBox,
    font: GhostFont,
    single_align: Align,
) {
    let old = ghost.old_text.as_str();
    let new = ghost.new_text.as_str();
    if old == new {
        return;
    }

    let (cx0, cy0, cw, ch) = (cell_box.x, cell_box.y, cell_box.w, cell_box.h);
    let clip = cell_box.clip;
    let x = cx0 + TEXT_PAD_PX;
    let avail = (cw - 2.0 * TEXT_PAD_PX).max(0.0);
    let full_size = font.size;

    let mut line = |x: f32,
                    y: f32,
                    text: String,
                    size: f32,
                    color: &str,
                    align: Align,
                    strike: bool,
                    preview: bool| {
        commands.push(DrawCmd::Text {
            x,
            y,
            text: text.into(),
            font_size: size,
            color: color.into(),
            clip,
            align,
            bold: font.bold,
            italic: font.italic,
            underline: font.underline,
            underline_style: font.underline_style,
            strike,
            highlight: Some(
                if preview {
                    GHOST_INS_HIGHLIGHT
                } else {
                    GHOST_DEL_HIGHLIGHT
                }
                .into(),
            ),
            dashed_underline: preview,
            font_family: font.family.clone(),
            number_format: None,
            ghost: preview,
            chart: false,
            rotation_deg: None,
            rotation_box: None,
            rotation_valign: None,
            stacked: false,
            rtl: false,
            reading_order: None,
            explicit_align: false,
            wrap: None,
            runs: Vec::new(),
        });
    };

    if old.is_empty() || new.is_empty() {
        let (text, color, strike, preview) = if old.is_empty() {
            (new, GHOST_INS_COLOR, false, true)
        } else {
            (old, GHOST_DEL_COLOR, true, false)
        };
        let x = match single_align {
            Align::Left => cx0 + TEXT_PAD_PX,
            Align::Right => cx0 + cw - TEXT_PAD_PX,
            Align::Center => cx0 + cw / 2.0,
        };
        line(
            x,
            baseline_y(cy0, ch, full_size, None),
            ellipsize(text, avail, full_size),
            full_size,
            color,
            single_align,
            strike,
            preview,
        );
        return;
    }

    let old_width = ghost_text_width(old, full_size);
    let new_width = ghost_text_width(new, full_size);
    if old_width + GHOST_GAP_PX + new_width <= avail + GHOST_FIT_EPSILON_PX {
        let baseline = baseline_y(cy0, ch, full_size, None);
        line(
            x,
            baseline,
            old.to_string(),
            full_size,
            GHOST_DEL_COLOR,
            Align::Left,
            true,
            false,
        );
        line(
            x + old_width + GHOST_GAP_PX,
            baseline,
            new.to_string(),
            full_size,
            GHOST_INS_COLOR,
            Align::Left,
            false,
            true,
        );
        return;
    }

    let line_ratio = (ASCENT_RATIO + DESCENT_RATIO) * geometry::PX_PER_PT as f32;
    let scale = (ch / (2.0 * full_size * line_ratio)).clamp(GHOST_MIN_SCALE, 1.0);
    let size = full_size * scale;
    let line_h = size * line_ratio;
    let top = cy0 + ((ch - 2.0 * line_h) / 2.0).max(0.0);
    let first_baseline = top + size * geometry::PX_PER_PT as f32 * ASCENT_RATIO;
    line(
        x,
        first_baseline,
        ellipsize(new, avail, size),
        size,
        GHOST_INS_COLOR,
        Align::Left,
        false,
        true,
    );
    line(
        x,
        first_baseline + line_h,
        ellipsize(old, avail, size),
        size,
        GHOST_DEL_COLOR,
        Align::Left,
        true,
        false,
    );
}

/// estimated advance width of `text` at `size`, deliberately generous so fit
/// decisions err toward ellipsizing rather than overlap.
fn ghost_text_width(text: &str, size: f32) -> f32 {
    text.chars().count() as f32 * size * geometry::PX_PER_PT as f32 * GHOST_CHAR_W_RATIO
}

/// `text` unchanged when its estimate fits `budget`, else a truncated prefix
/// ending in `…`.
fn ellipsize(text: &str, budget: f32, size: f32) -> String {
    if ghost_text_width(text, size) <= budget + GHOST_FIT_EPSILON_PX {
        return text.to_string();
    }
    let char_w = size * geometry::PX_PER_PT as f32 * GHOST_CHAR_W_RATIO;
    let keep = (((budget + GHOST_FIT_EPSILON_PX) / char_w) as i32 - 1).max(0) as usize;
    let prefix: String = text.chars().take(keep).collect();
    format!("{prefix}…")
}

fn emit_inherited_fills(
    commands: &mut Vec<DrawCmd>,
    sheet: &Sheet,
    fx: &mut FrameStyles,
    rows: &AxisLayout,
    cols: &AxisLayout,
    merges: &MergeIndex,
    geom: &GridGeometry,
) {
    xlsx_model::open_timing! {
        let _timing = xlsx_model::open_timing::span("style_fills");
    }
    if sheet.col_styles.is_empty()
        && sheet.row_styles.is_empty()
        && fx.tables.is_empty()
        && fx.xf(None).fill.is_none()
    {
        return;
    }
    xlsx_model::open_timing! {
        xlsx_model::open_timing::count("style_fill_rows", rows.tracks.len() as u64);
        xlsx_model::open_timing::count("style_fill_cols", cols.tracks.len() as u64);
        xlsx_model::open_timing::count("style_fill_cells", (rows.tracks.len() * cols.tracks.len()) as u64);
    }
    for col in &cols.tracks {
        let origin_x = if col.pinned { 0.0 } else { -cols.scroll };
        let mut run: Option<(f32, f32, u32, ResolvedFill, f32)> = None;
        for row in &rows.tracks {
            let at = CellRef::new(row.index, col.index);
            let merge = merges.covering(at);
            let origin_y = if row.pinned { 0.0 } else { -rows.scroll };
            // borrowed for the run comparison: a uniform column (one row style,
            // or one banded fill) clones the fill once per run, not per cell.
            let fill = if sheet.cell(at).is_some() || merge.is_some_and(|merge| merge.start != at) {
                None
            } else {
                fx.xf_at(at).fill.as_ref()
            };
            if let Some((_, end, last, previous, origin)) = &mut run
                && fill == Some(&*previous)
                && row.index == *last + 1
                && merge.is_none()
                && (matches!(previous, ResolvedFill::Solid(_)) || *origin == origin_y)
            {
                *end = row.end;
                *last = row.index;
                continue;
            }
            if let Some((start, end, _, fill, origin)) = run.take() {
                commands.push(fill.command(
                    Rect {
                        x: col.start,
                        y: start,
                        w: col.end - col.start,
                        h: end - start,
                    },
                    (origin_x, origin),
                ));
            }
            if let Some(fill) = fill {
                if merge.is_some() {
                    if let Some(bx) = cell_box(geom, rows, cols, merges, at) {
                        commands.push(fill.command(bx.clip, (origin_x, origin_y)));
                    }
                } else {
                    run = Some((row.start, row.end, row.index, fill.clone(), origin_y));
                }
            }
        }
        if let Some((start, end, _, fill, origin_y)) = run
            && end > start
        {
            commands.push(fill.command(
                Rect {
                    x: col.start,
                    y: start,
                    w: (col.end - col.start).max(0.0),
                    h: end - start,
                },
                (origin_x, origin_y),
            ));
        }
    }
    for merge in &sheet.merges {
        let at = merge.start;
        if sheet.cell(at).is_none()
            && (!rows.contains(at.row) || !cols.contains(at.col))
            && merges.scrolled_at(at).is_none_or(|(m, _, _)| m == merge)
            && let Some(bx) = cell_box(geom, rows, cols, merges, at)
            && let Some(fill) = &fx.xf_at(at).fill
        {
            let origin = (
                if at.col < cols.frozen {
                    0.0
                } else {
                    -cols.scroll
                },
                if at.row < rows.frozen {
                    0.0
                } else {
                    -rows.scroll
                },
            );
            commands.push(fill.command(bx.clip, origin));
        }
    }
}

fn emit_inherited_borders(
    commands: &mut Vec<DrawCmd>,
    sheet: &Sheet,
    fx: &mut FrameStyles,
    rows: &AxisLayout,
    cols: &AxisLayout,
    merges: &MergeIndex,
    geom: &GridGeometry,
) {
    xlsx_model::open_timing! {
        let _timing = xlsx_model::open_timing::span("style_borders");
    }
    if sheet.row_styles.is_empty() && sheet.col_styles.is_empty() && fx.xf(None).border.is_none() {
        return;
    }
    xlsx_model::open_timing! {
        xlsx_model::open_timing::count("style_border_rows", rows.tracks.len() as u64);
        xlsx_model::open_timing::count("style_border_cols", cols.tracks.len() as u64);
        xlsx_model::open_timing::count("style_border_cells", (rows.tracks.len() * cols.tracks.len()) as u64);
    }
    for row in &rows.tracks {
        let above = row.index.checked_sub(1).filter(|row| !rows.contains(*row));
        for col in &cols.tracks {
            let at = CellRef::new(row.index, col.index);
            if merges.covering(at).is_some_and(|merge| merge.start != at) {
                continue;
            }
            let left = col.index.checked_sub(1).filter(|col| !cols.contains(*col));
            let empty = sheet.cell(at).is_none();
            // a valued cell's own border is drawn by the cell pass, and only the
            // first laid-out row and column can inherit an edge from off-grid.
            if !empty && above.is_none() && left.is_none() {
                continue;
            }
            let xf = fx.xf_at(at).clone();
            if empty && let Some(border) = &xf.border {
                emit_borders(commands, geom, rows, cols, merges, fx, at, border);
            }
            if above.is_none() && left.is_none() {
                continue;
            }
            let Some(bx) = cell_box(geom, rows, cols, merges, at) else {
                continue;
            };
            if let Some(row) = above
                && xf.border.as_ref().is_none_or(|border| border.top.is_none())
                && bx.y >= bx.clip.y
                && bx.y <= bx.clip.y + bx.clip.h
            {
                let neighbor = fx.xf_at(CellRef::new(row, at.col));
                if let Some(edge) = neighbor
                    .border
                    .as_ref()
                    .and_then(|border| border.bottom.as_ref())
                {
                    commands.push(border_line(
                        bx.clip.x,
                        bx.y,
                        bx.clip.x + bx.clip.w,
                        bx.y,
                        edge,
                    ));
                }
            }
            if let Some(col) = left
                && xf
                    .border
                    .as_ref()
                    .is_none_or(|border| border.left.is_none())
                && bx.x >= bx.clip.x
                && bx.x <= bx.clip.x + bx.clip.w
            {
                let neighbor = fx.xf_at(CellRef::new(at.row, col));
                if let Some(edge) = neighbor
                    .border
                    .as_ref()
                    .and_then(|border| border.right.as_ref())
                {
                    commands.push(border_line(
                        bx.x,
                        bx.clip.y,
                        bx.x,
                        bx.clip.y + bx.clip.h,
                        edge,
                    ));
                }
            }
        }
    }
    for merge in &sheet.merges {
        let at = merge.start;
        if sheet.cell(at).is_none()
            && (!rows.contains(at.row) || !cols.contains(at.col))
            && merges.scrolled_at(at).is_none_or(|(m, _, _)| m == merge)
        {
            let xf = fx.xf_at(at).clone();
            if let Some(border) = &xf.border {
                emit_borders(commands, geom, rows, cols, merges, fx, at, border);
            }
        }
    }
}

/// visible cells that draw: inside the range and not a covered merge cell
/// (only a merge's anchor draws). yields `(anchor, cell)` in row-major order.
fn visible_anchors<'a>(
    sheet: &'a Sheet,
    rows: &AxisLayout,
    cols: &AxisLayout,
    merges: &MergeIndex,
) -> Vec<(CellRef, &'a xlsx_model::Cell)> {
    let mut cells = Vec::new();
    for row_range in &rows.ranges {
        for col_range in &cols.ranges {
            cells.extend(sheet.iter_cells_in_rect(row_range.clone(), col_range.clone()));
        }
    }
    cells.sort_unstable_by_key(|(at, _)| (at.row, at.col));
    cells.dedup_by_key(|(at, _)| (at.row, at.col));
    cells.retain(|(at, _)| match merges.covering(*at) {
        Some(merge) => merge.start == *at,
        None => true,
    });
    cells
}

/// whether the painter draws a hyperlink's own label at `at`, which it does
/// only at the link range's start and only when the cell has no text of its own.
fn draws_hyperlink_label(links: &HyperlinkIndex, at: CellRef) -> bool {
    links.at(at).is_some_and(|link| {
        link.range.start == at && link.display.as_ref().is_some_and(|d| !d.is_empty())
    })
}

type ScrolledAnchor = (CellRange, CellRef, CellBox);

#[cfg(test)]
thread_local! {
    static MERGE_LOOKUPS: std::cell::Cell<usize> = const { std::cell::Cell::new(0) };
    static MERGE_INDEXES: std::cell::Cell<usize> = const { std::cell::Cell::new(0) };
    static MERGE_PROBES: std::cell::Cell<usize> = const { std::cell::Cell::new(0) };
    static LINK_PROBES: std::cell::Cell<usize> = const { std::cell::Cell::new(0) };
    static SKIP_SCROLLED: std::cell::Cell<bool> = const { std::cell::Cell::new(false) };
}

fn merge_probe<T>(entry: T) -> T {
    #[cfg(test)]
    MERGE_PROBES.set(MERGE_PROBES.get() + 1);
    entry
}

/// per-pass merge coverage: merges shorter than `MERGE_ROW_CAP` are indexed
/// per hinted row, taller or inverted merges are `contains`-scanned.
struct MergeIndex<'a> {
    merges: &'a [CellRange],
    rows: BTreeMap<u32, MergeRow>,
    entries: Vec<(u32, u32, u32, u32)>,
    scanned: Vec<u32>,
    scrolled: BTreeMap<(u32, u32), ScrolledAnchor>,
    tall: Vec<(u32, u32)>,
}

#[derive(Clone, Copy)]
struct MergeRow {
    /// span of this row's merges in `MergeIndex::entries`.
    start: u32,
    end: u32,
    /// column-disjoint entries sort by start column and binary-search.
    by_col: bool,
}

/// row-height cutoff between indexed and scanned merges.
const MERGE_ROW_CAP: u32 = 64;

impl<'a> MergeIndex<'a> {
    /// indexes short merges over `hint` rows (plus every anchor row); other
    /// merges — inverted, taller than `MERGE_ROW_CAP` — are scanned per query.
    fn new(merges: &'a [CellRange], hint: RangeInclusive<u32>) -> Self {
        #[cfg(test)]
        MERGE_INDEXES.set(MERGE_INDEXES.get() + 1);
        let (hint_start, hint_end) = (*hint.start(), *hint.end());
        let mut entries: Vec<(u32, u32, u32, u32)> = Vec::new();
        let mut scanned = Vec::new();
        for (index, merge) in merges.iter().enumerate() {
            if merge.end.row < merge.start.row || merge.end.row - merge.start.row >= MERGE_ROW_CAP {
                scanned.push(index as u32);
                continue;
            }
            entries.push((
                merge.start.row,
                merge.start.col,
                merge.end.col,
                index as u32,
            ));
            for row in merge.start.row.max(hint_start)..=merge.end.row.min(hint_end) {
                if row != merge.start.row {
                    entries.push((row, merge.start.col, merge.end.col, index as u32));
                }
            }
        }
        entries.sort_by_key(|entry| (entry.0, entry.1));
        let mut rows = BTreeMap::new();
        let mut i = 0;
        while i < entries.len() {
            let mut j = i + 1;
            while j < entries.len() && entries[j].0 == entries[i].0 {
                j += 1;
            }
            let group = &mut entries[i..j];
            let by_col = group.windows(2).all(|w| w[0].2 < w[1].1);
            if !by_col {
                group.sort_by_key(|entry| entry.3);
            }
            rows.insert(
                entries[i].0,
                MergeRow {
                    start: i as u32,
                    end: j as u32,
                    by_col,
                },
            );
            i = j;
        }
        Self {
            merges,
            rows,
            entries,
            scanned,
            scrolled: BTreeMap::new(),
            tall: Vec::new(),
        }
    }

    fn scrolled_at(&self, at: CellRef) -> Option<&ScrolledAnchor> {
        (!self.scrolled.is_empty()).then(|| self.scrolled.get(&(at.row, at.col)))?
    }

    fn tall_in(&self, start: u32, end: u32) -> &[(u32, u32)] {
        let first = self
            .tall
            .partition_point(|&(_, max)| merge_probe(max) < start);
        let past = self
            .tall
            .partition_point(|&(i, _)| self.merges[merge_probe(i) as usize].start.col <= end);
        &self.tall[first..past]
    }

    fn visible_tall(&self, rows: &AxisLayout, cols: &AxisLayout) -> Option<Vec<(u32, u32)>> {
        let limit = rows.tracks.len().saturating_mul(cols.tracks.len());
        let mut tall = Vec::new();
        let key = |m: &CellRange| (m.start.col, m.start.row);
        let (mut ordered, mut last) = (true, (0, 0));
        for &i in &self.scanned {
            let m = &self.merges[i as usize];
            if m.contains(m.start)
                && rows.intersects_sorted(m.start.row, m.end.row)
                && cols.intersects_sorted(m.start.col, m.end.col)
            {
                if tall.len() == limit {
                    return None;
                }
                ordered &= last <= key(m);
                last = key(m);
                tall.push((i, m.end.col));
            }
        }
        if !ordered {
            tall.sort_unstable_by_key(|&(i, _)| key(&self.merges[i as usize]));
        }
        let mut crossing_stacks = false;
        for i in 1..tall.len() {
            let (j, right) = tall[i - 1];
            let prev = &self.merges[j as usize];
            let m = &self.merges[tall[i].0 as usize];
            if prev.overlaps(m) {
                return None;
            }
            crossing_stacks |= right >= m.start.col && prev.start.col != m.start.col;
            tall[i].1 = right.max(m.end.col);
        }
        if crossing_stacks {
            let mut by_row = tall.clone();
            by_row.sort_unstable_by_key(|&(i, _)| self.merges[i as usize].start.row);
            let mut active = BTreeMap::new();
            for (i, _) in by_row {
                let m = self.merges[i as usize];
                while let Some((&right, &(left, bottom))) = active.range(m.start.col..).next()
                    && merge_probe(left) <= m.end.col
                {
                    if bottom >= m.start.row {
                        return None;
                    }
                    active.remove(&right);
                }
                active.insert(m.end.col, (m.start.col, m.end.row));
            }
        }
        Some(tall)
    }

    fn index_scrolled(
        &mut self,
        sheet: &Sheet,
        geom: &GridGeometry,
        rows: &AxisLayout,
        cols: &AxisLayout,
        fx: &mut FrameStyles,
        ghosts: &[GhostEdit],
    ) {
        #[cfg(test)]
        if SKIP_SCROLLED.get() {
            return;
        }
        let row = rows.scrolled_line();
        let group = row.and_then(|r| self.rows.get(&r));
        let row = row.filter(|_| group.is_none_or(|g| g.by_col));
        let col = cols.scrolled_line();
        if (row.is_none() && col.is_none()) || rows.tracks.is_empty() || cols.tracks.is_empty() {
            return;
        }
        let inherited = !sheet.row_styles.is_empty()
            || !sheet.col_styles.is_empty()
            || !fx.tables.is_empty()
            || fx.xf(None).paints_blank();
        let empty = sheet.iter_cells().next().is_none();
        if empty && !inherited && sheet.hyperlinks.is_empty() && ghosts.is_empty() {
            return;
        }
        let Some(tall) = self.visible_tall(rows, cols) else {
            return;
        };
        self.tall = tall;
        let mut candidates = Vec::new();
        if let Some(group) = group.filter(|g| g.by_col) {
            let mut entries = &self.entries[group.start as usize..group.end as usize];
            for span in &cols.ranges {
                let first = entries.partition_point(|e| merge_probe(e).1.max(e.2) < span.start);
                let past = entries.partition_point(|e| merge_probe(e).1 < span.end);
                for entry in &entries[first..past] {
                    if merge_probe(entry).1 <= entry.2 {
                        candidates.push((entry.3, false));
                    }
                }
                entries = &entries[past..];
            }
        }
        if let Some(c) = col {
            let mut next = 0;
            for span in &rows.ranges {
                for (&r, group) in self.rows.range(span.start..span.end) {
                    if r >= next
                        && group.by_col
                        && let Some(i) = self.in_row(group, c)
                    {
                        let m = self.merges[i as usize];
                        next = m.end.row.saturating_add(1);
                        if row.is_none_or(|r| !(m.start.row..=m.end.row).contains(&r)) {
                            candidates.push((i, false));
                        }
                    }
                }
            }
        }
        let indices = match (row, col) {
            (None, Some(c)) => self.tall_in(c, c),
            _ => &self.tall,
        };
        for &(i, _) in indices {
            let m = self.merges[merge_probe(i) as usize];
            if row.is_some_and(|r| (m.start.row..=m.end.row).contains(&r))
                || col.is_some_and(|c| (m.start.col..=m.end.col).contains(&c))
            {
                candidates.push((i, false));
            }
        }
        let key = |&(i, _): &(u32, bool)| {
            let at = self.merges[i as usize].start;
            (at.row, at.col)
        };
        candidates.sort_unstable_by_key(key);
        let mut gap = (0, 0);
        let mut missing = 0;
        for (i, marked) in &mut candidates {
            let at = self.merges[*i as usize].start;
            if !empty && (gap.0 != at.row || gap.1 <= at.col) {
                let next = sheet
                    .iter_cells_in_rect(at.row..at.row.saturating_add(1), at.col..MAX_COLS)
                    .next();
                gap = (at.row, next.map_or(MAX_COLS, |(cell, _)| cell.col));
            }
            *marked = (!empty && gap.1 == at.col) || (inherited && fx.xf_at(at).paints_blank());
            missing += usize::from(!*marked);
        }
        let links = sheet.hyperlinks.iter().map(|link| {
            #[cfg(test)]
            LINK_PROBES.set(LINK_PROBES.get() + 1);
            (link.range.start.row, link.range.start.col)
        });
        let mut starts = links.chain(ghosts.iter().map(|g| (g.row, g.col)));
        while missing > 0
            && let Some(at) = starts.next()
        {
            if let Ok(i) = candidates.binary_search_by_key(&at, key)
                && !candidates[i].1
            {
                candidates[i].1 = true;
                missing -= 1;
            }
        }
        for (i, marked) in candidates {
            let m = self.merges[i as usize];
            let at = m.start;
            if marked
                && m.end.row < MAX_ROWS
                && m.end.col < MAX_COLS
                && !sheet.row_hidden(at.row)
                && !sheet.col_hidden(at.col)
                && geom.row_y(at.row + 1) > geom.row_y(at.row)
                && geom.col_x(at.col + 1) > geom.col_x(at.col)
                && let Some((r, y)) = rows.merge_span(at.row, m.end.row, |r| geom.row_y(r))
                && let Some((c, x)) = cols.merge_span(at.col, m.end.col, |c| geom.col_x(c))
                && (r != at.row || c != at.col)
                && !self.overlaps_in_view(m, rows, cols)
            {
                let bx = box_from_spans(x, y, geom.row_y(m.end.row + 1) - geom.row_y(at.row));
                self.scrolled
                    .insert((at.row, at.col), (m, CellRef::new(r, c), bx));
            }
        }
    }

    fn overlaps_in_view(&self, m: CellRange, rows: &AxisLayout, cols: &AxisLayout) -> bool {
        let (a, b) = (m.start, m.end);
        let overlaps = |i: u32| {
            let n = self.merges[merge_probe(i) as usize];
            n != m
                && n.contains(n.start)
                && n.overlaps(&m)
                && rows.intersects_sorted(a.row.max(n.start.row), b.row.min(n.end.row))
                && cols.intersects_sorted(a.col.max(n.start.col), b.col.min(n.end.col))
        };
        if b.row - a.row < MERGE_ROW_CAP
            && self.tall_in(a.col, b.col).iter().any(|&(i, _)| overlaps(i))
        {
            return true;
        }
        let first = rows.ranges.partition_point(|r| r.end <= a.row);
        let past = rows.ranges.partition_point(|r| r.start <= b.row);
        for span in &rows.ranges[first..past] {
            let range = span.start.max(a.row)..span.end.min(b.row + 1);
            for (_, group) in self.rows.range(range) {
                if !group.by_col {
                    return true;
                }
                let entries = &self.entries[group.start as usize..group.end as usize];
                let first = entries.partition_point(|e| merge_probe(e).1.max(e.2) < a.col);
                let end = entries.partition_point(|e| merge_probe(e).1 <= b.col);
                if entries[first..end].iter().any(|entry| overlaps(entry.3)) {
                    return true;
                }
            }
        }
        false
    }

    fn in_row(&self, row: &MergeRow, col: u32) -> Option<u32> {
        let mut entries = &self.entries[row.start as usize..row.end as usize];
        if row.by_col {
            let p = entries.partition_point(|e| merge_probe(e).1 <= col);
            entries = &entries[p.checked_sub(1)?..p];
        }
        entries
            .iter()
            .find(|e| merge_probe(e).1 <= col && col <= e.2)
            .map(|e| e.3)
    }

    fn covering_in_view(&self, at: CellRef) -> Option<CellRange> {
        #[cfg(test)]
        MERGE_LOOKUPS.set(MERGE_LOOKUPS.get() + 1);
        let short = self.rows.get(&at.row).and_then(|g| self.in_row(g, at.col));
        self.tall_in(at.col, at.col)
            .iter()
            .map(|&(i, _)| i)
            .filter(|&i| self.merges[merge_probe(i) as usize].contains(at))
            .chain(short)
            .min()
            .map(|i| self.merges[i as usize])
    }

    /// the merge (if any) that covers `at`.
    fn covering(&self, at: CellRef) -> Option<CellRange> {
        let in_row = self.rows.get(&at.row).and_then(|row| {
            let entries = &self.entries[row.start as usize..row.end as usize];
            if row.by_col {
                let p = entries.partition_point(|entry| entry.1 <= at.col);
                p.checked_sub(1)
                    .and_then(|i| entries.get(i))
                    .filter(|entry| entry.2 >= at.col)
                    .map(|entry| entry.3)
            } else {
                entries
                    .iter()
                    .find(|entry| entry.1 <= at.col && at.col <= entry.2)
                    .map(|entry| entry.3)
            }
        });
        let scanned = self
            .scanned
            .iter()
            .copied()
            .find(|&i| self.merges[i as usize].contains(at));
        #[cfg(test)]
        {
            MERGE_LOOKUPS.set(MERGE_LOOKUPS.get() + 1);
            if let Some(row) = self.rows.get(&at.row) {
                assert_eq!(self.in_row(row, at.col), in_row);
            }
            let last = scanned.unwrap_or(u32::MAX);
            let probes = self.scanned.partition_point(|&i| i <= last);
            MERGE_PROBES.set(MERGE_PROBES.get() + probes);
        }
        match (in_row, scanned) {
            (Some(m), Some(s)) => Some(self.merges[m.min(s) as usize]),
            (Some(m), None) => Some(self.merges[m as usize]),
            (None, s) => s.map(|i| self.merges[i as usize]),
        }
    }
}

fn spill_blank(
    sheet: &Sheet,
    links: &HyperlinkIndex,
    merges: &MergeIndex,
    fx: &mut FrameStyles,
    date_system: xlsx_model::DateSystem,
    neighbour: CellRef,
) -> bool {
    let dates = fx.conventions.dates.as_deref();
    merges.covering(neighbour).is_none()
        && sheet.cell(neighbour).is_none_or(|cell| {
            let xf = fx.xf(cell.style);
            !renders_output(&cell.value, &xf.format_code, date_system, dates)
        })
        && !draws_hyperlink_label(links, neighbour)
}

/// Excel lets text that outgrows its cell run into the blank cells beside it,
/// towards whichever side its alignment points. The run stops at the first
/// neighbour that draws something, at a merge, at a frozen-pane split, and at
/// the edge of the columns this frame lays out.
#[allow(clippy::too_many_arguments)]
fn spill_clip(
    geom: &GridGeometry,
    cols: &AxisLayout,
    sheet: &Sheet,
    links: &HyperlinkIndex,
    merges: &MergeIndex,
    fx: &mut FrameStyles,
    date_system: xlsx_model::DateSystem,
    at: CellRef,
    cell: &xlsx_model::Cell,
    align: Align,
    cell_box: CellBox,
) -> Rect {
    if !matches!(cell.value, CellValue::Text { .. })
        || merges.covering(at).is_some()
        || fx.xf(cell.style).wrap_or_shrink
    {
        return cell_box.clip;
    }
    let Ok(anchor) = cols
        .tracks
        .binary_search_by_key(&at.col, |track| track.index)
    else {
        return cell_box.clip;
    };
    let mut blank = |col| {
        spill_blank(
            sheet,
            links,
            merges,
            fx,
            date_system,
            CellRef::new(at.row, col),
        )
    };
    let pane = cols.tracks[anchor].pinned;
    let mut first = anchor;
    if matches!(align, Align::Right | Align::Center) {
        while first > 0
            && cols.tracks[first - 1].pinned == pane
            && blank(cols.tracks[first - 1].index)
        {
            first -= 1;
        }
    }
    let mut last = anchor;
    if matches!(align, Align::Left | Align::Center) {
        while last + 1 < cols.tracks.len()
            && cols.tracks[last + 1].pinned == pane
            && blank(cols.tracks[last + 1].index)
        {
            last += 1;
        }
    }
    if first == anchor && last == anchor {
        return cell_box.clip;
    }
    cols.span(
        cols.tracks[first].index,
        cols.tracks[last].index,
        |column| geom.col_x(column),
    )
    .map_or(cell_box.clip, |span| Rect {
        x: span.start,
        y: cell_box.clip.y,
        w: span.end - span.start,
        h: cell_box.clip.h,
    })
}

/// hyperlink lookup for one render pass: per-row entries when ranges are
/// column-disjoint, else scans `hyperlinks` order like a linear search.
struct HyperlinkIndex<'a> {
    links: &'a [Hyperlink],
    rows: BTreeMap<u32, LinkRow>,
    entries: Vec<(u32, u32, u32, u32)>,
    scanned: Vec<u32>,
}

#[derive(Clone, Copy)]
struct LinkRow {
    /// span of this row's links in `HyperlinkIndex::entries`.
    start: u32,
    end: u32,
    /// true when the row's ranges are column-disjoint and binary-searchable.
    by_col: bool,
}

/// a range spanning more rows than this is scanned instead of indexed per row.
const LINK_ROW_CAP: u32 = 64;

/// total expanded row entries an index build may hold before further ranges
/// fall back to scanning.
const LINK_ENTRY_CAP: usize = 1 << 20;

impl<'a> HyperlinkIndex<'a> {
    fn new(links: &'a [Hyperlink]) -> Self {
        let mut entries: Vec<(u32, u32, u32, u32)> = Vec::new();
        let mut scanned = Vec::new();
        for (index, link) in links.iter().enumerate() {
            let range = link.range;
            if range.end.row - range.start.row >= LINK_ROW_CAP
                || entries.len() + (range.end.row - range.start.row + 1) as usize > LINK_ENTRY_CAP
            {
                scanned.push(index as u32);
                continue;
            }
            for row in range.start.row..=range.end.row {
                entries.push((row, range.start.col, range.end.col, index as u32));
            }
        }
        entries.sort_by_key(|entry| (entry.0, entry.1));
        let mut rows = BTreeMap::new();
        let mut i = 0;
        while i < entries.len() {
            let mut j = i + 1;
            while j < entries.len() && entries[j].0 == entries[i].0 {
                j += 1;
            }
            let group = &mut entries[i..j];
            let by_col = group.windows(2).all(|w| w[0].2 < w[1].1);
            if !by_col {
                group.sort_by_key(|entry| entry.3);
            }
            rows.insert(
                entries[i].0,
                LinkRow {
                    start: i as u32,
                    end: j as u32,
                    by_col,
                },
            );
            i = j;
        }
        Self {
            links,
            rows,
            entries,
            scanned,
        }
    }

    /// the first link in `hyperlinks` order (if any) that covers `at`.
    fn at(&self, at: CellRef) -> Option<&'a Hyperlink> {
        let in_row = self.rows.get(&at.row).and_then(|row| {
            let entries = &self.entries[row.start as usize..row.end as usize];
            if row.by_col {
                let p = entries.partition_point(|entry| entry.1 <= at.col);
                p.checked_sub(1)
                    .and_then(|i| entries.get(i))
                    .filter(|entry| entry.2 >= at.col)
                    .map(|entry| entry.3)
            } else {
                entries
                    .iter()
                    .find(|entry| entry.1 <= at.col && at.col <= entry.2)
                    .map(|entry| entry.3)
            }
        });
        let scanned = self
            .scanned
            .iter()
            .copied()
            .find(|&i| self.links[i as usize].range.contains(at));
        let index = match (in_row, scanned) {
            (Some(m), Some(s)) => m.min(s),
            (Some(m), None) => m,
            (None, s) => s?,
        };
        Some(&self.links[index as usize])
    }
}

/// viewport-local `(x, y, w, h)` of a cell's box, spanning its merged range
/// when `at` anchors one.
fn cell_box(
    geom: &GridGeometry,
    rows: &AxisLayout,
    cols: &AxisLayout,
    merges: &MergeIndex,
    at: CellRef,
) -> Option<CellBox> {
    if let Some(&(_, _, bx)) = merges.scrolled_at(at) {
        return Some(bx);
    }
    ordinary_box(geom, rows, cols, merges, at)
}

fn ordinary_box(
    geom: &GridGeometry,
    rows: &AxisLayout,
    cols: &AxisLayout,
    merges: &MergeIndex,
    at: CellRef,
) -> Option<CellBox> {
    let (end_col, end_row) = match merges.covering(at) {
        Some(merge) => (merge.end.col, merge.end.row),
        None => (at.col, at.row),
    };
    let col = cols.span(at.col, end_col, |column| geom.col_x(column))?;
    let row = rows.span(at.row, end_row, |row| geom.row_y(row))?;
    let whole_h = geom.row_y(end_row.saturating_add(1)) - geom.row_y(at.row);
    Some(box_from_spans(col, row, whole_h))
}

fn box_from_spans(col: AxisSpan, row: AxisSpan, whole_h: f32) -> CellBox {
    CellBox {
        x: col.raw_start,
        y: row.raw_start,
        w: col.raw_end - col.raw_start,
        h: row.raw_end - row.raw_start,
        whole_h,
        clip: Rect {
            x: col.start,
            y: row.start,
            w: col.end - col.start,
            h: row.end - row.start,
        },
    }
}

/// everything the frame resolves once per xf id instead of once per cell.
#[derive(Clone)]
struct ResolvedXf {
    format_code: Arc<str>,
    font: Option<ResolvedFont>,
    fill: Option<ResolvedFill>,
    border: Option<ResolvedBorder>,
    h: Option<HAlign>,
    v: Option<VAlign>,
    indent: u32,
    /// wrap_text or shrink_to_fit — both suppress text spill.
    wrap_or_shrink: bool,
    wrap: bool,
    text_rotation: Option<u16>,
    reading_order: Option<u32>,
}

impl ResolvedXf {
    fn paints_blank(&self) -> bool {
        self.fill.is_some()
            || self.border.as_ref().is_some_and(|b| {
                b.top.is_some() || b.left.is_some() || b.bottom.is_some() || b.right.is_some()
            })
    }

    /// This xf over a table style: each fill and font facet the cell leaves as
    /// the normal style has takes the table's. A font without a color under a
    /// normal font that has one is the cell's own automatic color and stays.
    fn under_table(&self, table: &DifferentialFormat, normal: &ResolvedFont) -> Self {
        let mut xf = self.clone();
        if xf.fill.is_none() {
            xf.fill = table
                .fill
                .as_deref()
                .map(|color| ResolvedFill::Solid(color.into()));
        }
        let fontless = xf.font.is_none();
        let font = xf.font.get_or_insert_with(ResolvedFont::default);
        if (fontless || font.color == normal.color)
            && let Some(color) = &table.font_color
        {
            font.color = Some(color.as_str().into());
        }
        if font.bold == normal.bold {
            font.bold = table.bold.unwrap_or(font.bold);
        }
        if font.italic == normal.italic {
            font.italic = table.italic.unwrap_or(font.italic);
        }
        xf
    }
}

#[derive(Clone, PartialEq)]
enum ResolvedFill {
    Solid(Arc<str>),
    Pattern {
        pattern: PatternType,
        fg: Arc<str>,
        bg: Arc<str>,
    },
}

impl ResolvedFill {
    fn resolve(styles: &Stylesheet, fill: &Fill) -> Option<Self> {
        match fill {
            Fill::None => None,
            Fill::Solid(color) => styles
                .resolve_color(color)
                .map(|color| Self::Solid(color.into())),
            Fill::Pattern { pattern, fg, bg } => Some(Self::Pattern {
                pattern: *pattern,
                fg: fg
                    .as_ref()
                    .and_then(|color| styles.resolve_color(color))
                    .unwrap_or_else(|| "#000000".into())
                    .into(),
                bg: bg
                    .as_ref()
                    .and_then(|color| styles.resolve_color(color))
                    .unwrap_or_else(|| "#ffffff".into())
                    .into(),
            }),
        }
    }

    fn command(&self, rect: Rect, (origin_x, origin_y): (f32, f32)) -> DrawCmd {
        let Rect { x, y, w, h } = rect;
        match self {
            Self::Solid(color) => DrawCmd::FillRect {
                x,
                y,
                w,
                h,
                color: color.clone(),
                clip: None,
            },
            Self::Pattern { pattern, fg, bg } => DrawCmd::PatternFill {
                x,
                y,
                w,
                h,
                pattern: *pattern,
                fg: fg.clone(),
                bg: bg.clone(),
                origin_x,
                origin_y,
                clip: None,
            },
        }
    }
}

#[derive(Clone, Default)]
struct ResolvedFont {
    size_pt: Option<f64>,
    family: Option<Arc<str>>,
    bold: bool,
    italic: bool,
    underline: bool,
    underline_style: Option<RunUnderline>,
    strike: bool,
    color: Option<Arc<str>>,
}

#[derive(Clone)]
struct ResolvedBorder {
    top: Option<ResolvedBorderEdge>,
    left: Option<ResolvedBorderEdge>,
    bottom: Option<ResolvedBorderEdge>,
    right: Option<ResolvedBorderEdge>,
}

#[derive(Clone)]
struct ResolvedBorderEdge {
    width: f32,
    style: Option<Arc<str>>,
    color: Arc<str>,
}

/// per-frame xf cache: each style id resolves once. sparse map — cell style
/// ids are workbook-controlled `u32`s, so indexing a vec by them is unsafe.
struct FrameStyles<'a> {
    styles: &'a Stylesheet,
    conventions: &'a FormatConventions,
    xfs: HashMap<u32, Arc<ResolvedXf>>,
    defaults: ColumnDefaults<'a>,
    tables: SheetTables<'a>,
    table_xfs: HashMap<(u32, usize, u16), Arc<ResolvedXf>>,
}

impl<'a> FrameStyles<'a> {
    fn new(
        styles: &'a Stylesheet,
        sheet: &'a Sheet,
        tables: &'a [Table],
        id: SheetId,
        conventions: &'a FormatConventions,
    ) -> Self {
        FrameStyles {
            styles,
            conventions,
            xfs: HashMap::new(),
            defaults: ColumnDefaults::new(sheet),
            tables: SheetTables::new(tables, id),
            table_xfs: HashMap::new(),
        }
    }

    /// The xf a cell renders with: its own, or its row's or column's default,
    /// over the style of a table covering it.
    fn xf_at(&mut self, at: CellRef) -> &Arc<ResolvedXf> {
        let style = self.defaults.effective_style(at);
        if self.tables.is_empty() {
            return self.xf(style);
        }
        let Some((table, mask)) = self.tables.locate(at) else {
            return self.xf(style);
        };
        let (styles, xfs, tables) = (self.styles, &mut self.xfs, &self.tables);
        let dates = self.conventions.dates.as_deref();
        self.table_xfs
            .entry((style.unwrap_or(0), table, mask))
            .or_insert_with(|| {
                let format = tables.format(table, mask);
                let normal = Self::cached(xfs, styles, Some(0), dates).font.clone();
                let xf = Self::cached(xfs, styles, style, dates);
                Arc::new(xf.under_table(&format, &normal.unwrap_or_default()))
            })
    }

    fn xf(&mut self, style: Option<u32>) -> &Arc<ResolvedXf> {
        Self::cached(
            &mut self.xfs,
            self.styles,
            style,
            self.conventions.dates.as_deref(),
        )
    }

    fn cached<'x>(
        xfs: &'x mut HashMap<u32, Arc<ResolvedXf>>,
        styles: &Stylesheet,
        style: Option<u32>,
        dates: Option<&DateConventions>,
    ) -> &'x Arc<ResolvedXf> {
        let style = style.unwrap_or(0);
        xfs.entry(style)
            .or_insert_with(|| Arc::new(Self::resolve(styles, Some(style), dates)))
    }

    fn resolve(
        styles: &Stylesheet,
        style: Option<u32>,
        dates: Option<&DateConventions>,
    ) -> ResolvedXf {
        let format_code = match (style.map(|s| styles.format_code_for(s)), dates) {
            (Some(FormatCode::Custom(code)), _) => Arc::from(code),
            (Some(FormatCode::Builtin(14)), Some(dates)) => Arc::from(dates.short_date.as_str()),
            (Some(FormatCode::Builtin(22)), Some(dates)) => {
                let hour = if dates.time.starts_with("hh") {
                    "hh"
                } else {
                    "h"
                };
                Arc::from(format!("{} {hour}:mm", dates.short_date))
            }
            (Some(FormatCode::Builtin(id)), _) => {
                Arc::from(builtin_format_code(id).unwrap_or("General"))
            }
            (None, _) => Arc::from("General"),
        };
        let font = style
            .and_then(|s| styles.font_for(s))
            .map(|font| ResolvedFont {
                size_pt: font.size_pt,
                family: font.name.as_deref().map(Arc::from),
                bold: font.bold,
                italic: font.italic,
                underline: font.underline != RunUnderline::None,
                underline_style: font.underline_style(),
                strike: font.strike,
                color: font
                    .color
                    .as_ref()
                    .and_then(|c| styles.resolve_color(c))
                    .map(Arc::from),
            });
        let fill = style
            .and_then(|s| styles.fill_for(s))
            .and_then(|fill| ResolvedFill::resolve(styles, fill));
        let border = style
            .and_then(|s| styles.border_for(s))
            .map(|border| ResolvedBorder {
                top: border
                    .top
                    .as_ref()
                    .map(|edge| Self::resolve_edge(styles, edge)),
                left: border
                    .left
                    .as_ref()
                    .map(|edge| Self::resolve_edge(styles, edge)),
                bottom: border
                    .bottom
                    .as_ref()
                    .map(|edge| Self::resolve_edge(styles, edge)),
                right: border
                    .right
                    .as_ref()
                    .map(|edge| Self::resolve_edge(styles, edge)),
            });
        let (h, v, indent, wrap_or_shrink, wrap, text_rotation, reading_order) = style
            .and_then(|s| styles.alignment_for(s))
            .map_or((None, None, 0, false, false, None, None), |a| {
                let indent = match a.h {
                    Some(HAlign::Left | HAlign::Right) => a.indent.unwrap_or(0).min(MAX_INDENT),
                    _ => 0,
                };
                (
                    a.h,
                    a.v,
                    indent,
                    a.wrap_text || a.shrink_to_fit,
                    wrap::wraps(a),
                    a.text_rotation,
                    a.reading_order,
                )
            });
        ResolvedXf {
            format_code,
            font,
            fill,
            border,
            h,
            v,
            indent,
            wrap_or_shrink,
            wrap,
            text_rotation,
            reading_order,
        }
    }

    fn resolve_edge(styles: &Stylesheet, edge: &BorderEdge) -> ResolvedBorderEdge {
        let (width, style) = border_stroke(edge.style);
        ResolvedBorderEdge {
            width,
            style: style.map(Arc::from),
            color: edge
                .color
                .as_ref()
                .and_then(|c| styles.resolve_color(c))
                .map_or_else(|| Arc::from(BORDER_COLOR), Arc::from),
        }
    }
}

struct CellLabels<'a> {
    wb: &'a Workbook,
    conventions: &'a FormatConventions,
    print: Option<&'a PrintMetrics>,
    hyperlink_color: Arc<str>,
    text_color: Arc<str>,
    fallback_font_family: Arc<str>,
    indent_step: f32,
}

impl<'a> CellLabels<'a> {
    fn new(
        wb: &'a Workbook,
        conventions: &'a FormatConventions,
        print: Option<&'a PrintMetrics>,
    ) -> Self {
        let styles = &wb.styles;
        Self {
            wb,
            conventions,
            print,
            hyperlink_color: styles.theme.slot(10).unwrap_or(HYPERLINK_COLOR).into(),
            text_color: TEXT_COLOR.into(),
            fallback_font_family: print.map_or_else(
                || geometry::normal_font_family(styles).into(),
                |m| m.font_family.as_str().into(),
            ),
            indent_step: geometry::indent_step_px(styles, print),
        }
    }

    #[allow(clippy::too_many_arguments)]
    fn command(
        &self,
        at: CellRef,
        cell: &xlsx_model::Cell,
        xf: &ResolvedXf,
        cell_box: impl FnOnce() -> Option<CellBox>,
        hyperlink: Option<&Hyperlink>,
        conditional: Option<&DifferentialFormat>,
        text_runs: Option<&CellTextRuns<'_>>,
        error_text: Option<&str>,
    ) -> Option<DrawCmd> {
        let wb = self.wb;
        let styles = &wb.styles;
        let conventions = self.conventions;
        let print = self.print;
        let primary = cell_display_text(
            xf,
            wb.date_system,
            cell,
            conventions,
            conditional.and_then(|format| format.font_color.as_deref()),
            &self.text_color,
        );
        let hyperlink_only = primary.is_none();
        let (mut text, color, parts) = primary.or_else(|| {
            hyperlink
                .filter(|link| link.range.start == at)
                .and_then(|link| link.display.clone())
                .filter(|display| !display.is_empty())
                .map(|display| (display.into(), self.hyperlink_color.clone(), Vec::new()))
        })?;
        if matches!(cell.value, CellValue::Error { .. })
            && let Some(replacement) = error_text
        {
            if replacement.is_empty() {
                return None;
            }
            text = replacement.into();
        }
        let use_link_style =
            hyperlink.is_some() && styles.font_for(cell.style.unwrap_or(0)).is_none();
        let color = if use_link_style {
            self.hyperlink_color.clone()
        } else {
            color
        };

        let cell_box = cell_box()?;
        let font = xf.font.as_ref();
        let size = font
            .and_then(|f| f.size_pt)
            .map(|p| p as f32)
            .unwrap_or_else(|| print.map_or(FONT_SIZE_PT, |m| m.font_size_pt));
        let align = resolve_align(xf, &cell.value);
        let valign = xf.v;
        let wraps = xf.wrap;
        let bold = conditional
            .and_then(|format| format.bold)
            .unwrap_or_else(|| font.is_some_and(|f| f.bold));
        let italic = conditional
            .and_then(|format| format.italic)
            .unwrap_or_else(|| font.is_some_and(|f| f.italic));
        let underline = font.is_some_and(|f| f.underline);
        let underline_style = font.and_then(|f| f.underline_style);
        let strike = font.is_some_and(|f| f.strike);
        let font_family = font
            .and_then(|f| f.family.clone())
            .or_else(|| Some(self.fallback_font_family.clone()));
        let text = match font_family
            .as_deref()
            .and_then(ooxml_drawingml::SymbolFont::named)
        {
            Some(face) if parts.is_empty() && matches!(cell.value, CellValue::Text { .. }) => face
                .display_text(&text)
                .map_or(text, |symbol| symbol.text.into()),
            _ => text,
        };
        let rtl = text_runs::reads_right_to_left(xf.reading_order, &text);
        let runs = match (text_runs, &cell.value) {
            (Some(lookup), CellValue::Text { value })
                if !hyperlink_only && parts.is_empty() && cell.formula.is_none() =>
            {
                match lookup(at) {
                    Some(runs)
                        if *text == **value
                            && resolve_text_rotation(xf.text_rotation) == (None, false) =>
                    {
                        let runs = text_runs::cell_runs(&text, runs, styles, use_link_style);
                        text_runs::directed(&text, runs, rtl)
                    }
                    _ => Vec::new(),
                }
            }
            _ => Vec::new(),
        };

        let left_pad = print.map_or(TEXT_PAD_PX, |m| 3.0 * 96.0 / m.dpi);
        let right_pad = print.map_or(TEXT_PAD_PX, |m| 2.0 * 96.0 / m.dpi);
        let pad_width = print.map_or(2.0 * TEXT_PAD_PX, |m| 5.0 * 96.0 / m.dpi);
        let indent = xf.indent as f32 * self.indent_step;
        let (left_indent, right_indent) = match xf.h {
            Some(HAlign::Left) => (indent, 0.0),
            Some(HAlign::Right) => (0.0, indent),
            _ => (0.0, 0.0),
        };
        let tx = match align {
            Align::Left => cell_box.x + left_pad + left_indent,
            Align::Right => cell_box.x + cell_box.w - right_pad - right_indent,
            Align::Center => cell_box.x + cell_box.w / 2.0,
        };
        let text_width = (cell_box.w - pad_width - left_indent - right_indent).max(0.0);
        let print_dpi = print.map(|m| f64::from(m.dpi));
        let run_sizes = (!runs.is_empty()).then(|| text_runs::size_range(size, &text, &runs));
        let variable_wrap = wraps
            && run_sizes.is_some_and(|(smallest, largest)| smallest < largest)
            && size.is_finite()
            && size > 0.0;
        let run_size = run_sizes.and_then(|(_, largest)| {
            if variable_wrap {
                Some(size)
            } else {
                rich_runs_have_room(
                    &text,
                    text_width,
                    cell_box.whole_h,
                    size,
                    largest,
                    wraps,
                    print,
                )
                .then_some(largest)
            }
        });
        let (runs, line_size) = match run_size {
            Some(run_size) => (runs, run_size),
            None => (Vec::new(), size),
        };
        let ty = text_baseline(cell_box, line_size, valign, print);
        let number_format = (!parts.is_empty() || matches!(cell.value, CellValue::Number { .. }))
            .then(|| NumberFormatLayout {
                left: cell_box.x + left_pad + left_indent,
                width: text_width,
                parts,
                general: match cell.value {
                    CellValue::Number { value }
                        if value.is_finite()
                            && xlsx_model::numfmt::is_general(&cell.value, &xf.format_code) =>
                    {
                        Some(value)
                    }
                    _ => None,
                },
                overflow: matches!(cell.value, CellValue::Number { .. }),
            });
        let (rotation_deg, stacked) = if hyperlink_only {
            (None, false)
        } else {
            resolve_text_rotation(xf.text_rotation)
        };
        let align = if rotation_deg == Some(90.0)
            && matches!(xf.h, None | Some(HAlign::General))
            && matches!(cell.value, CellValue::Text { .. })
        {
            Align::Right
        } else {
            align
        };
        let clip = cell_box.clip;
        let stacked = stacked && !matches!(cell.value, CellValue::Number { .. });
        let rotated = rotation_deg.is_some() || stacked;
        let rotation_valign = rotated.then_some(resolve_rotation_valign(valign));
        let mut text_box = Rect {
            x: cell_box.x,
            y: cell_box.y,
            w: cell_box.w,
            h: cell_box.h,
        };
        if rotation_deg == Some(90.0) && matches!(cell.value, CellValue::Text { .. }) {
            let horizontal_pad = print
                .map_or(TEXT_PAD_PX, |m| 2.0 * 96.0 / m.dpi)
                .min(text_box.w / 2.0);
            text_box.x += horizontal_pad;
            text_box.w -= 2.0 * horizontal_pad;
            if rotation_valign == Some(TextValign::Bottom) {
                let bottom_pad = print.map_or(TEXT_PAD_PX, |m| 3.0 * 96.0 / m.dpi);
                text_box.h = (text_box.h - bottom_pad).max(0.0);
            }
        }
        let rotation_box = rotated.then_some(text_box);
        let wrap = (wraps
            && !rotated
            && matches!(cell.value, CellValue::Text { .. })
            && number_format.as_ref().is_none_or(|layout| {
                layout
                    .parts
                    .iter()
                    .all(|part| part.kind == xlsx_model::numfmt::FormatPartKind::Padding)
            }))
        .then(|| {
            let mut line_height = wrapped_line_height(line_size, print_dpi);
            if variable_wrap && line_height == 0.0 {
                line_height = size * geometry::PX_PER_PT as f32;
            }
            TextWrap {
                width: text_width,
                line_height,
                valign: resolve_rotation_valign(valign),
                max_lines: if variable_wrap {
                    None
                } else {
                    wrap::max_wrapped_lines(cell_box.whole_h + 1.0, line_height, line_size)
                },
            }
        });
        let number_format = number_format.filter(|_| wrap.is_none());
        let (tx, ty, clip, number_format) = if stacked {
            (
                cell_box.x + cell_box.w / 2.0,
                cell_box.y + cell_box.h / 2.0,
                cell_box.clip,
                None,
            )
        } else if let Some(deg) = rotation_deg {
            let number_format = number_format.map(|mut layout| {
                layout.left = 0.0;
                layout.width = rotated_available_length(text_box.w, text_box.h, deg, size);
                layout
            });
            (
                cell_box.x + cell_box.w / 2.0,
                cell_box.y + cell_box.h / 2.0,
                cell_box.clip,
                number_format,
            )
        } else {
            (tx, ty, clip, number_format)
        };
        Some(DrawCmd::Text {
            x: tx,
            y: ty,
            text,
            font_size: size,
            color,
            clip,
            align,
            bold,
            italic,
            underline: hyperlink_only || use_link_style || underline,
            underline_style,
            strike,
            highlight: None,
            dashed_underline: false,
            font_family,
            number_format,
            ghost: false,
            chart: false,
            rotation_deg,
            rotation_box,
            rotation_valign,
            stacked,
            rtl,
            reading_order: match xf.reading_order {
                Some(1) => Some(ReadingOrder::Ltr),
                Some(2) => Some(ReadingOrder::Rtl),
                _ => None,
            },
            explicit_align: !matches!(
                xf.h,
                None | Some(HAlign::General | HAlign::Fill | HAlign::Justify)
            ),
            wrap,
            runs,
        })
    }
}

/// display string and resolved font color for a cell, or `None` when it renders
/// nothing. a `[Red]`-style number-format color overrides `font_color`, which
/// overrides the xf's font color.
fn cell_display_text(
    xf: &ResolvedXf,
    date_system: xlsx_model::DateSystem,
    cell: &xlsx_model::Cell,
    conventions: &FormatConventions,
    font_color: Option<&str>,
    default_color: &Arc<str>,
) -> Option<(Arc<str>, Arc<str>, Vec<xlsx_model::numfmt::FormatPart>)> {
    if matches!(cell.value, CellValue::Empty) {
        return None;
    }
    let formatted =
        format_value_with_separators(&cell.value, &xf.format_code, date_system, conventions);
    if formatted.text.is_empty() && formatted.layout.is_empty() {
        return None;
    }
    let color = formatted.color.map_or_else(
        || {
            font_color.map(Arc::from).unwrap_or_else(|| {
                xf.font
                    .as_ref()
                    .and_then(|font| font.color.clone())
                    .unwrap_or_else(|| default_color.clone())
            })
        },
        Arc::from,
    );
    Some((formatted.text.into(), color, formatted.layout))
}

/// The cell's number-format code; absent `s` uses xf 0.
pub fn format_code_for_cell(styles: &Stylesheet, cell: &xlsx_model::Cell) -> String {
    format_code_for_style(styles, cell.style.unwrap_or(0))
}

/// The number-format code of xf `style`.
pub(crate) fn format_code_for_style(styles: &Stylesheet, style: u32) -> String {
    match styles.format_code_for(style) {
        FormatCode::Custom(c) => c.to_string(),
        FormatCode::Builtin(id) => builtin_format_code(id).unwrap_or("General").to_string(),
    }
}

/// Width-free formatted text for exports and clipboard.
pub fn display_text(
    styles: &Stylesheet,
    date_system: xlsx_model::DateSystem,
    cell: &xlsx_model::Cell,
) -> String {
    if matches!(cell.value, CellValue::Empty) {
        return String::new();
    }
    let code = format_code_for_cell(styles, cell);
    format_value(&cell.value, &code, date_system).text
}

/// horizontal anchor for a cell: an explicit xf alignment wins, otherwise the
/// value type decides (numbers right, booleans center, text/errors left).
fn resolve_align(xf: &ResolvedXf, value: &CellValue) -> Align {
    let text_side = match value {
        CellValue::Text { value }
            if resolve_text_rotation(xf.text_rotation) == (None, false)
                && text_runs::begins_at_the_right(value) =>
        {
            Align::Right
        }
        _ => Align::Left,
    };
    let type_default = match value {
        CellValue::Number { .. } => Align::Right,
        CellValue::Bool { .. } => Align::Center,
        _ => text_side,
    };
    match xf.h {
        Some(HAlign::Left) => Align::Left,
        Some(HAlign::Fill) | Some(HAlign::Justify) => text_side,
        Some(HAlign::Right) => Align::Right,
        Some(HAlign::Center) | Some(HAlign::CenterContinuous) | Some(HAlign::Distributed) => {
            Align::Center
        }
        Some(HAlign::General) | None => type_default,
    }
}

fn resolve_text_rotation(raw: Option<u16>) -> (Option<f32>, bool) {
    match raw {
        Some(255) => (None, true),
        Some(v @ 1..=90) => (Some(v as f32), false),
        Some(v @ 91..=180) => (Some(-((v - 90) as f32)), false),
        _ => (None, false),
    }
}

pub fn rotated_available_length(cell_w: f32, cell_h: f32, deg: f32, font_size_pt: f32) -> f32 {
    let line = font_size_pt * geometry::PX_PER_PT as f32 * 1.2;
    let rad = deg.abs().to_radians();
    let cos = fmath::cos(rad).abs();
    let sin = fmath::sin(rad).abs();
    let mut available = f32::INFINITY;
    if cos > 1e-6 {
        available = available.min((cell_w - line * sin) / cos);
    }
    if sin > 1e-6 {
        available = available.min((cell_h - line * cos) / sin);
    }
    if !available.is_finite() {
        available = cell_w.max(cell_h);
    }
    available.max(0.0)
}

fn resolve_rotation_valign(v: Option<VAlign>) -> TextValign {
    match v {
        Some(VAlign::Top) => TextValign::Top,
        Some(VAlign::Center | VAlign::Justify | VAlign::Distributed) => TextValign::Center,
        Some(VAlign::Bottom) | None => TextValign::Bottom,
    }
}

/// Pixel step between the baselines of wrapped text `size_pt` tall.
fn wrapped_line_height(size_pt: f32, print_dpi: Option<f64>) -> f32 {
    geometry::row_pt_to_px(geometry::line_pitch_pt(f64::from(size_pt), print_dpi))
}

/// Whether a cell box `height` px tall, the whole row or merged area, has room
/// for the layout of a rich cell whose largest run is `run_size`; without it
/// the cell paints as plain text. Unwrapped, that run's ascent and descent as
/// its baseline takes them must fit the box. Wrapped, in the box and a pixel
/// as the line limit takes it, the lines row autofit counts for the text must
/// fit at that run's pitch, and no fewer of them may show than in the cell's
/// own `size`, up to that size's limit. Geometry that is not finite never fits.
fn rich_runs_have_room(
    text: &str,
    width: f32,
    height: f32,
    size: f32,
    run_size: f32,
    wraps: bool,
    print: Option<&PrintMetrics>,
) -> bool {
    if !wraps {
        let extent = match print {
            None => {
                let size_px = run_size * geometry::PX_PER_PT as f32;
                size_px * ASCENT_RATIO + size_px * DESCENT_RATIO
            }
            Some(metrics) => {
                let ratio = run_size / metrics.font_size_pt * 96.0 / metrics.dpi;
                metrics.font_ascent * ratio + metrics.font_descent * ratio
            }
        };
        return extent <= height;
    }
    let height = height + 1.0;
    let print_dpi = print.map(|metrics| f64::from(metrics.dpi));
    let shown = wrap::estimated_line_count(text, width, f64::from(size));
    let lines_fit = shown as f32 * wrapped_line_height(run_size, print_dpi) <= height;
    if !lines_fit {
        return false;
    }
    let limit = |pt: f32| wrap::max_wrapped_lines(height, wrapped_line_height(pt, print_dpi), pt);
    let Some(rich) = limit(run_size) else {
        return true;
    };
    let plain = limit(size);
    if plain.is_some_and(|plain| rich >= plain) {
        return true;
    }
    let shown = plain.map_or(shown, |plain| shown.min(plain as usize));
    (rich as usize) >= shown
}

/// Alphabetic baseline in pixels for a point-sized cell font.
fn baseline_y(cy0: f32, ch: f32, size: f32, valign: Option<VAlign>) -> f32 {
    let size_px = size * geometry::PX_PER_PT as f32;
    match valign {
        Some(VAlign::Top) => cy0 + TEXT_PAD_PX + size_px * ASCENT_RATIO,
        Some(VAlign::Center | VAlign::Justify | VAlign::Distributed) => {
            cy0 + (ch + size_px * (ASCENT_RATIO - DESCENT_RATIO)) / 2.0
        }
        Some(VAlign::Bottom) | None => cy0 + ch - TEXT_PAD_PX - size_px * DESCENT_RATIO,
    }
}

fn text_baseline(
    cell: CellBox,
    size: f32,
    valign: Option<VAlign>,
    print: Option<&PrintMetrics>,
) -> f32 {
    let Some(metrics) = print else {
        return baseline_y(cell.y, cell.h, size, valign);
    };
    let ratio = size / metrics.font_size_pt * 96.0 / metrics.dpi;
    let ascent = metrics.font_ascent * ratio;
    let descent = metrics.font_descent * ratio;
    match valign {
        Some(VAlign::Top) => cell.y + ascent,
        Some(VAlign::Center | VAlign::Justify | VAlign::Distributed) => {
            cell.y + (cell.h + ascent - descent) / 2.0
        }
        Some(VAlign::Bottom) | None => cell.y + cell.h - descent,
    }
}

/// emit the set edges of a cell's border. a shared interior edge draws once:
/// the bottom (right) edge is skipped when the neighbor declares its own top (left) edge.
#[allow(clippy::too_many_arguments)]
fn emit_borders(
    commands: &mut Vec<DrawCmd>,
    geom: &GridGeometry,
    rows: &AxisLayout,
    cols: &AxisLayout,
    merges: &MergeIndex,
    fx: &mut FrameStyles,
    at: CellRef,
    border: &ResolvedBorder,
) {
    let scrolled = merges.scrolled_at(at);
    let Some(bx) = scrolled
        .map(|&(_, _, bx)| bx)
        .or_else(|| ordinary_box(geom, rows, cols, merges, at))
    else {
        return;
    };
    let (x, y) = (bx.x, bx.y);
    let (x2, y2) = (x + bx.w, y + bx.h);
    let clip = bx.clip;
    let (clip_x2, clip_y2) = (clip.x + clip.w, clip.y + clip.h);

    if let Some(edge) = &border.top
        && y >= clip.y
        && y <= clip_y2
    {
        commands.push(border_line(clip.x, y, clip_x2, y, edge));
    }
    if let Some(edge) = &border.left
        && x >= clip.x
        && x <= clip_x2
    {
        commands.push(border_line(x, clip.y, x, clip_y2, edge));
    }
    if let Some(&(m, first, _)) = scrolled {
        let mut neighbor = |row, col, pick: fn(&ResolvedBorder) -> bool| {
            let at = CellRef::new(row, col);
            let range = merges
                .covering_in_view(at)
                .unwrap_or(CellRange::new(at, at));
            cols.span(col, range.end.col, |c| geom.col_x(c)).is_some()
                && rows.span(row, range.end.row, |r| geom.row_y(r)).is_some()
                && fx.xf_at(range.start).border.as_ref().is_some_and(pick)
        };
        let snap = |v: f32, end: f32| if (v - end).abs() <= 0.5 { end } else { v };
        let (x2, y2) = (snap(x2, clip_x2), snap(y2, clip_y2));
        if let Some(edge) = &border.bottom
            && (clip.y..=clip_y2).contains(&y2)
            && !neighbor(m.end.row + 1, first.col, |b| b.top.is_some())
        {
            commands.push(border_line(clip.x, y2, clip_x2, y2, edge));
        }
        if let Some(edge) = &border.right
            && (clip.x..=clip_x2).contains(&x2)
            && !neighbor(first.row, m.end.col + 1, |b| b.left.is_some())
        {
            commands.push(border_line(x2, clip.y, x2, clip_y2, edge));
        }
        return;
    }
    let (end_col, end_row) = match merges.covering(at) {
        Some(m) => (m.end.col, m.end.row),
        None => (at.col, at.row),
    };
    if let Some(edge) = &border.bottom
        && y2 >= clip.y
        && y2 <= clip_y2
        && !(ordinary_box(geom, rows, cols, merges, CellRef::new(end_row + 1, at.col)).is_some()
            && neighbor_edge(merges, fx, end_row + 1, at.col, |b| b.top.is_some()))
    {
        commands.push(border_line(clip.x, y2, clip_x2, y2, edge));
    }
    if let Some(edge) = &border.right
        && x2 >= clip.x
        && x2 <= clip_x2
        && !(ordinary_box(geom, rows, cols, merges, CellRef::new(at.row, end_col + 1)).is_some()
            && neighbor_edge(merges, fx, at.row, end_col + 1, |b| b.left.is_some()))
    {
        commands.push(border_line(x2, clip.y, x2, clip_y2, edge));
    }
}

/// true when the cell at `(row, col)` has a border satisfying `pick`.
fn neighbor_edge(
    merges: &MergeIndex,
    fx: &mut FrameStyles,
    row: u32,
    col: u32,
    pick: impl Fn(&ResolvedBorder) -> bool,
) -> bool {
    if row >= xlsx_model::MAX_ROWS || col >= xlsx_model::MAX_COLS {
        return false;
    }
    let at = CellRef::new(row, col);
    let at = merges.covering(at).map_or(at, |merge| merge.start);
    fx.xf_at(at).border.as_ref().is_some_and(pick)
}

/// one border edge as a `Line`, carrying the resolved width, dash and color.
fn border_line(x1: f32, y1: f32, x2: f32, y2: f32, edge: &ResolvedBorderEdge) -> DrawCmd {
    DrawCmd::Line {
        x1,
        y1,
        x2,
        y2,
        width: edge.width,
        color: edge.color.clone(),
        style: edge.style.clone(),
        rail: (edge.style.as_deref() == Some("double")).then_some(edge.width / 3.0),
        clip: None,
    }
}

/// map a border weight to a `(stroke width, dash style)`.
fn border_stroke(style: BorderStyle) -> (f32, Option<&'static str>) {
    match style {
        BorderStyle::Hair => (1.0, Some("dotted")),
        BorderStyle::Thin => (1.0, None),
        BorderStyle::Medium => (2.0, None),
        BorderStyle::Thick => (3.0, None),
        BorderStyle::Dashed => (1.0, Some("dashed")),
        BorderStyle::Dotted => (1.0, Some("dotted")),
        BorderStyle::Double => (3.0, Some("double")),
        BorderStyle::MediumDashed => (2.0, Some("mediumDashed")),
        BorderStyle::DashDot => (1.0, Some("dashDot")),
        BorderStyle::MediumDashDot => (2.0, Some("mediumDashDot")),
        BorderStyle::DashDotDot => (1.0, Some("dashDotDot")),
        BorderStyle::MediumDashDotDot => (2.0, Some("mediumDashDotDot")),
        BorderStyle::SlantDashDot => (1.0, Some("slantDashDot")),
    }
}

#[cfg(test)]
mod merged_grid_tests;

#[cfg(test)]
mod wrap_tests;

#[cfg(test)]
mod text_runs_tests;

#[cfg(test)]
mod tests {
    #[test]
    fn pattern_border_display_list_preserves_pattern_and_dash_styles() {
        let mut wb = Workbook::default();
        let mut sheet = Sheet::new("Sheet1");
        for (col, token) in [
            "mediumDashed",
            "dashDot",
            "mediumDashDot",
            "dashDotDot",
            "mediumDashDotDot",
            "slantDashDot",
        ]
        .into_iter()
        .enumerate()
        {
            let mut format = wb.styles.cell_format(None);
            format.fill = serde_json::from_value(serde_json::json!({"Pattern": {
                "pattern": "lightUp", "fg": {"Rgb": "#123456"}, "bg": {"Rgb": "#fedcba"}
            }}))
            .unwrap();
            format.border.top = Some(xlsx_model::BorderEdge {
                style: BorderStyle::from_sml(token),
                color: Some(xlsx_model::Color::Rgb("#654321".into())),
            });
            let style = wb.styles.intern_cell_format(&format).unwrap();
            sheet.set_cell(
                CellRef::new(1, col as u32),
                Cell {
                    style,
                    ..Cell::default()
                },
            );
        }
        let mut format = wb.styles.cell_format(None);
        format.fill = serde_json::from_value(serde_json::json!({"Pattern": {
            "pattern": "gray125", "fg": "Auto", "bg": null
        }}))
        .unwrap();
        let style = wb.styles.intern_cell_format(&format).unwrap();
        sheet.set_cell(
            CellRef::new(1, 6),
            Cell {
                style,
                ..Cell::default()
            },
        );
        wb.sheets.push(sheet);
        let dl = build_display_list(
            &wb,
            SheetId(0),
            &Viewport {
                x: 3.0,
                y: 2.0,
                width: 500.0,
                height: 80.0,
            },
        )
        .unwrap();
        let zoomed = serde_json::to_value(scaled(dl.clone(), 2.0)).unwrap();
        let zoomed_fill = zoomed["commands"]
            .as_array()
            .unwrap()
            .iter()
            .find(|cmd| cmd["op"] == "patternFill")
            .unwrap();
        assert_eq!(zoomed_fill["originX"], -6.0);
        assert_eq!(zoomed_fill["pattern"], "lightUp");
        let json = serde_json::to_value(dl).unwrap();
        let cmds = json["commands"].as_array().unwrap();
        let fills: Vec<_> = cmds
            .iter()
            .filter(|cmd| cmd["op"] == "patternFill")
            .collect();
        assert_eq!(fills.len(), 7);
        assert_eq!(fills[0]["pattern"], "lightUp");
        assert_eq!(fills[0]["fg"], "#123456");
        assert_eq!(fills[0]["bg"], "#fedcba");
        assert_eq!(fills[0]["originX"], -3.0);
        assert_eq!(fills[0]["originY"], -2.0);
        assert_eq!(fills[6]["fg"], "#000000");
        assert_eq!(fills[6]["bg"], "#ffffff");
        let lines: Vec<_> = cmds
            .iter()
            .filter(|cmd| cmd["color"] == "#654321")
            .collect();
        assert_eq!(lines.len(), 6);
        for (line, token) in lines.iter().zip([
            "mediumDashed",
            "dashDot",
            "mediumDashDot",
            "dashDotDot",
            "mediumDashDotDot",
            "slantDashDot",
        ]) {
            assert_eq!(line["style"], token);
            assert_eq!(
                line["width"],
                if token.starts_with("medium") {
                    2.0
                } else {
                    1.0
                }
            );
        }
    }

    #[test]
    fn double_border_carries_its_rail_width() {
        let mut wb = Workbook::default();
        let mut sheet = Sheet::new("Sheet1");
        let mut format = wb.styles.cell_format(None);
        format.border.bottom = Some(xlsx_model::BorderEdge {
            style: BorderStyle::Double,
            color: Some(xlsx_model::Color::Rgb("#654321".into())),
        });
        let style = wb.styles.intern_cell_format(&format).unwrap();
        sheet.set_cell(
            CellRef::new(0, 0),
            Cell {
                style,
                ..Cell::default()
            },
        );
        wb.sheets.push(sheet);
        let dl = build_display_list(
            &wb,
            SheetId(0),
            &Viewport {
                x: 0.0,
                y: 0.0,
                width: 200.0,
                height: 60.0,
            },
        )
        .unwrap();
        for (factor, width, rail) in [(1.0, 3.0, 1.0), (2.0, 6.0, 2.0)] {
            let json = serde_json::to_value(scaled(dl.clone(), factor)).unwrap();
            let line = json["commands"]
                .as_array()
                .unwrap()
                .iter()
                .find(|cmd| cmd["style"] == "double")
                .unwrap();
            assert_eq!(
                (line["width"].as_f64(), line["rail"].as_f64()),
                (Some(width), Some(rail))
            );
        }
    }
    use super::*;
    use xlsx_model::Hyperlink;
    use xlsx_model::styles::{Alignment, Font, HAlign, Xf};
    use xlsx_model::workbook::{Cell, FreezePane, Sheet};

    fn text_cell(s: &str) -> Cell {
        Cell {
            value: CellValue::Text { value: s.into() },
            ..Cell::default()
        }
    }
    fn num_cell(n: f64) -> Cell {
        Cell {
            value: CellValue::Number { value: n },
            ..Cell::default()
        }
    }

    #[test]
    fn accounting_display_list_keeps_layout_at_column_widths() {
        for width in [12.0, 24.0] {
            let mut wb = Workbook::default();
            wb.styles.num_fmts.push((164, "_(€* #,##0_)".into()));
            wb.styles.cell_xfs.push(Xf {
                num_fmt_id: Some(164),
                ..Xf::default()
            });
            let mut sheet = Sheet::new("Sheet1");
            sheet.col_widths.insert(0, width);
            let mut cell = num_cell(12.0);
            cell.style = Some(0);
            sheet.set_cell(CellRef::new(0, 0), cell);
            wb.sheets.push(sheet);
            let viewport = Viewport {
                x: 0.0,
                y: 0.0,
                width: 400.0,
                height: 100.0,
            };
            let dl = build_display_list(&wb, SheetId(0), &viewport).unwrap();
            let command = dl
                .commands
                .iter()
                .find(|c| matches!(c, DrawCmd::Text { .. }))
                .unwrap();
            let json = serde_json::to_value(command).unwrap();
            assert_eq!(json["numberFormat"]["left"], 2.0);
            assert_eq!(
                json["numberFormat"]["width"],
                geometry::col_chars_to_px(width) - 4.0
            );
            assert_eq!(json["numberFormat"]["parts"][1]["kind"], "fill");
        }
    }

    #[test]
    fn regional_date_formats() {
        let mut styles = Stylesheet::default();
        let codes = [
            "d/m/yyyy",
            r"d\/m\/yyyy",
            "[$-407]d. mmmm yyyy",
            "[$-409]d mmmm yyyy",
            "[$-40C]mmmm",
            "[$-F800]",
            "[$-F400]",
            "m/d/yy",
            "[$-x-sysdate]yyyy",
            "[$-x-systime]h",
        ];
        for id in [14, 22, 15, 16, 17, 20].into_iter().chain(164..174) {
            styles.cell_xfs.push(Xf {
                num_fmt_id: Some(id),
                ..Xf::default()
            });
        }
        for (index, code) in codes.iter().enumerate() {
            styles.num_fmts.push((164 + index as u16, code.to_string()));
        }
        for (locale, short, long, month, abbr, sunday, date, full) in [
            (
                "de-DE",
                "dd.mm.yyyy",
                r#"dddd", "d". "mmmm" "yyyy"#,
                "Februar",
                "Feb",
                "Sonntag",
                "01.02.2026",
                "Sonntag, 1. Februar 2026",
            ),
            (
                "fr-FR",
                "dd/mm/yyyy",
                r#"dddd" "d" "mmmm" "yyyy"#,
                "février",
                "févr.",
                "dimanche",
                "01/02/2026",
                "dimanche 1 février 2026",
            ),
            (
                "en-GB",
                "dd/mm/yyyy",
                r#"dddd", "d" "mmmm" "yyyy"#,
                "February",
                "Feb",
                "Sunday",
                "01/02/2026",
                "Sunday, 1 February 2026",
            ),
            (
                "de-CH",
                "dd.mm.yyyy",
                r#"dddd", "d". "mmmm" "yyyy"#,
                "Februar",
                "Feb.",
                "Sonntag",
                "01.02.2026",
                "Sonntag, 1. Februar 2026",
            ),
            (
                "ja-JP",
                "yyyy/mm/dd",
                r#"yyyy"年"mmmmd"日"dddd"#,
                "2月",
                "2月",
                "日曜日",
                "2026/02/01",
                "2026年2月1日日曜日",
            ),
            ("en-US", "", "", "February", "Feb", "Sunday", "2/1/26", ""),
        ] {
            let language = &locale[..2];
            let us = locale == "en-US";
            let mut conventions = FormatConventions::default();
            if !us {
                conventions = serde_json::from_value(serde_json::json!({
                    "decimal": ".", "group": ",", "dates": {
                        "language": language, "shortDate": short, "longDate": long,
                        "time": if language == "ja" { "h:mm:ss" } else { "hh:mm:ss" },
                        "months": vec![month; 12], "monthsShort": vec![abbr; 12],
                        "weekdays": vec![sunday; 7]
                    }
                }))
                .unwrap();
            }
            for (value, hour) in [(46054.0, "0"), (46054.604166666664, "14")] {
                let padded = if us || language == "ja" {
                    hour.to_string()
                } else {
                    format!("{hour:0>2}")
                };
                let minute = if hour == "0" { "00" } else { "30" };
                let time = format!("{padded}:{minute}:00");
                let de = language == "de";
                let expected = [
                    date.to_string(),
                    format!("{date} {padded}:{minute}"),
                    format!("1-{abbr}-26"),
                    format!("1-{abbr}"),
                    format!("{abbr}-26"),
                    format!("{hour}:{minute}"),
                    if de { "1.2.2026" } else { "1/2/2026" }.into(),
                    "1/2/2026".into(),
                    if de {
                        "1. Februar 2026"
                    } else {
                        "1. February 2026"
                    }
                    .into(),
                    "1 February 2026".into(),
                    if language == "fr" {
                        "février"
                    } else {
                        "February"
                    }
                    .into(),
                    full.into(),
                    if us { String::new() } else { time.clone() },
                    if de { "2.1.26" } else { "2/1/26" }.into(),
                    if us { "2026" } else { full }.into(),
                    if us { hour.into() } else { time },
                ];
                for (i, expected) in expected.iter().enumerate() {
                    let xf =
                        FrameStyles::resolve(&styles, Some(i as u32), conventions.dates.as_deref());
                    let cell = num_cell(value);
                    let ds = xlsx_model::DateSystem::V1900;
                    let actual = format_value_with_separators(
                        &cell.value,
                        &xf.format_code,
                        ds,
                        &conventions,
                    );
                    assert_eq!(&actual.text, expected, "{locale} {i} {value}");
                    if us {
                        assert_eq!(actual, format_value(&cell.value, &xf.format_code, ds));
                    }
                }
            }
        }
    }

    #[test]
    fn narrow_date_display_list_enables_numeric_overflow() {
        let mut wb = Workbook::default();
        wb.styles.cell_xfs.push(Xf {
            num_fmt_id: Some(14),
            ..Xf::default()
        });
        let mut sheet = Sheet::new("Sheet1");
        sheet.col_widths.insert(0, 3.0);
        let mut cell = num_cell(43831.0);
        cell.style = Some(0);
        assert_eq!(display_text(&wb.styles, wb.date_system, &cell), "1/1/20");
        sheet.set_cell(CellRef::new(0, 0), cell);
        wb.sheets.push(sheet);
        let vp = Viewport {
            x: 0.0,
            y: 0.0,
            width: 200.0,
            height: 100.0,
        };
        let dl = build_display_list(&wb, SheetId(0), &vp).unwrap();
        let command = dl
            .commands
            .iter()
            .find(|c| matches!(c, DrawCmd::Text { .. }))
            .unwrap();
        let DrawCmd::Text {
            text,
            number_format: Some(layout),
            align,
            ..
        } = command
        else {
            panic!("missing numeric layout")
        };
        assert!(layout.overflow);
        let mut displayed = String::new();
        paint_number_format(
            text,
            layout,
            *align,
            |s| s.len() as f32 * 10.0,
            |run, _| displayed.push_str(run),
        );
        assert!(!displayed.is_empty() && displayed.chars().all(|c| c == '#'));
    }

    #[test]
    fn fill_only_sections_reach_the_painter() {
        let mut wb = Workbook::default();
        wb.styles.num_fmts.push((164, "*x".into()));
        wb.styles.cell_xfs.push(Xf {
            num_fmt_id: Some(164),
            ..Xf::default()
        });
        let mut cell = num_cell(12.0);
        cell.style = Some(0);
        assert_eq!(display_text(&wb.styles, wb.date_system, &cell), "");
        let mut sheet = Sheet::new("Sheet1");
        sheet.set_cell(CellRef::new(0, 0), cell);
        wb.sheets.push(sheet);
        let vp = Viewport {
            x: 0.0,
            y: 0.0,
            width: 200.0,
            height: 100.0,
        };
        let dl = build_display_list(&wb, SheetId(0), &vp).unwrap();
        assert!(
            dl.commands
                .iter()
                .any(|cmd| matches!(cmd, DrawCmd::Text { .. }))
        );
    }

    #[test]
    fn fractions_beyond_integer_range_paint_general_text() {
        for (value, code, expected) in [
            (1e18, "?/32", "1E+18"),
            (1_000_000_000_000.75, "?/?????????", "1E+12"),
        ] {
            let mut wb = Workbook::default();
            wb.styles.num_fmts.push((164, code.into()));
            wb.styles.cell_xfs.push(Xf {
                num_fmt_id: Some(164),
                ..Xf::default()
            });
            let mut cell = num_cell(value);
            cell.style = Some(0);
            assert_eq!(display_text(&wb.styles, wb.date_system, &cell), expected);
            let mut sheet = Sheet::new("Sheet1");
            sheet.set_cell(CellRef::new(0, 0), cell);
            wb.sheets.push(sheet);
            let vp = Viewport {
                x: 0.0,
                y: 0.0,
                width: 400.0,
                height: 100.0,
            };
            let dl = build_display_list(&wb, SheetId(0), &vp).unwrap();
            let texts: Vec<&str> = dl
                .commands
                .iter()
                .filter_map(|cmd| match cmd {
                    DrawCmd::Text { text, .. } => Some(&**text),
                    _ => None,
                })
                .collect();
            assert_eq!(texts, [expected]);
        }
    }

    #[test]
    fn structural_order_and_clip_rect() {
        let mut sheet = Sheet::new("Sheet1");
        sheet.set_cell(CellRef::new(0, 0), num_cell(42.0));
        sheet.set_cell(CellRef::new(0, 1), text_cell("hi"));
        let long = "a very long label that overflows its cell";
        sheet.set_cell(CellRef::new(0, 2), text_cell(long));
        let mut wb = Workbook::default();
        wb.sheets.push(sheet);

        let vp = Viewport {
            x: 0.0,
            y: 0.0,
            width: 400.0,
            height: 100.0,
        };
        let dl = build_display_list(&wb, SheetId(0), &vp).unwrap();

        assert_eq!(dl.width, 400.0);
        assert!(matches!(dl.commands[0], DrawCmd::FillRect { .. }));

        let first_text = dl
            .commands
            .iter()
            .position(|c| matches!(c, DrawCmd::Text { .. }));
        let last_line = dl
            .commands
            .iter()
            .rposition(|c| matches!(c, DrawCmd::Line { .. }));
        assert!(first_text.is_some() && last_line.is_some());
        assert!(last_line.unwrap() < first_text.unwrap());

        let texts: Vec<_> = dl
            .commands
            .iter()
            .filter(|c| matches!(c, DrawCmd::Text { .. }))
            .collect();
        assert_eq!(texts.len(), 3);

        let long_text = texts
            .iter()
            .find_map(|c| match c {
                DrawCmd::Text { text, clip, .. } if &**text == long => Some(clip),
                _ => None,
            })
            .unwrap();
        let dc = geometry::col_chars_to_px(geometry::DEFAULT_COL_WIDTH_CHARS);
        assert_eq!(long_text.x, dc * 2.0);
        assert_eq!(long_text.w, dc * 5.0);
    }

    #[test]
    fn planned_spills_end_at_the_last_touched_column() {
        let mut sheet = Sheet::new("Data");
        sheet.set_cell(CellRef::new(0, 0), text_cell("edge"));
        sheet.set_cell(CellRef::new(1, 0), text_cell("past"));
        sheet.set_cell(CellRef::new(2, 0), text_cell("fits"));
        let mut wb = Workbook::default();
        wb.sheets.push(sheet);
        let metrics = print_metrics_72("Calibri", 11.0);
        let geom = GridGeometry::for_print(&wb.sheets[0], &wb.styles, &metrics);
        let edge = geom.col_x(2);
        let spills = print_spill::collect(
            &wb,
            SheetId(0),
            &geom,
            &metrics,
            None,
            None,
            None,
            |_| None,
            |command, _| {
                let DrawCmd::Text { text, .. } = command else {
                    unreachable!()
                };
                let end = match &**text {
                    "edge" => edge,
                    "past" => edge.next_up(),
                    _ => geom.col_x(1),
                };
                Ok::<_, ()>((0.0, end))
            },
        )
        .unwrap();
        let ends: Vec<_> = spills.iter().map(|s| (s.at.row, s.last)).collect();
        assert_eq!(ends, [(0, 1), (1, 2)]);
        let viewport = Viewport {
            x: edge,
            y: 0.0,
            width: geom.col_x(3) - edge,
            height: geom.row_y(3),
        };
        assert!(spills[0].in_viewport(&geom, &viewport).is_none());
        let continuation = spills[1].in_viewport(&geom, &viewport).unwrap();
        assert!(matches!(
            continuation, DrawCmd::Text { x, clip, .. }
                if x < 0.0 && clip.x == 0.0 && clip.w == viewport.width
        ));
    }

    #[test]
    fn spill_measurements_share_text_and_stop_at_whole_clusters() {
        let label = "a\u{05b0}".repeat(16_383);
        let mut sheet = Sheet::new("Data");
        for row in 0..4 {
            sheet.set_cell(CellRef::new(row, 0), text_cell(&label));
            let stop = if row == 3 { 3 } else { 2 };
            sheet.set_cell(CellRef::new(row, stop), num_cell(1.0));
        }
        let mut wb = Workbook::default();
        wb.sheets.push(sheet);
        let metrics = print_metrics_72("Calibri", 11.0);
        let geom = GridGeometry::for_print(&wb.sheets[0], &wb.styles, &metrics);
        let mut calls = Vec::new();
        let spills = print_spill::collect(
            &wb,
            SheetId(0),
            &geom,
            &metrics,
            None,
            None,
            None,
            |_| None,
            |command, limit| {
                let DrawCmd::Text { text, x, .. } = command else {
                    unreachable!()
                };
                calls.push(limit + x);
                let width = print_spill::bounded_width(text, limit, 11.0, |prefix| {
                    assert!(prefix.ends_with('\u{05b0}'));
                    assert!(prefix.len() <= 512);
                    prefix.chars().count() as f32 * 5.0
                });
                Ok::<_, ()>((*x, x + width))
            },
        )
        .unwrap();
        assert_eq!(calls, [geom.col_x(2), geom.col_x(3)]);
        assert_eq!(spills.len(), 4);
        let viewport = Viewport {
            x: geom.col_x(1),
            y: 0.0,
            width: geom.col_x(3) - geom.col_x(1),
            height: geom.row_y(4),
        };
        let labels: Vec<_> = spills
            .iter()
            .map(|spill| match spill.in_viewport(&geom, &viewport).unwrap() {
                DrawCmd::Text { text, .. } => text,
                _ => unreachable!(),
            })
            .collect();
        assert!(labels.iter().all(|text| Arc::ptr_eq(&labels[0], text)));
        assert_eq!(&*labels[0], label);
    }

    /// A neighbour the painter draws is not blank, whatever draws it: it also
    /// paints a hyperlink's own label where the cell carries no text.
    #[test]
    fn spilling_text_stops_at_a_hyperlink_label() {
        let long = "a very long label that overflows its cell";
        let dc = geometry::col_chars_to_px(geometry::DEFAULT_COL_WIDTH_CHARS);
        let vp = Viewport {
            x: 0.0,
            y: 0.0,
            width: dc * 6.0,
            height: 100.0,
        };
        let clip_of = |sheet: Sheet| {
            let mut wb = Workbook::default();
            wb.sheets.push(sheet);
            build_display_list(&wb, SheetId(0), &vp)
                .unwrap()
                .commands
                .iter()
                .find_map(|command| match command {
                    DrawCmd::Text { text, clip, .. } if &**text == long => Some(clip.w),
                    _ => None,
                })
                .unwrap()
        };

        let mut sheet = Sheet::new("Sheet1");
        sheet.set_cell(CellRef::new(0, 1), text_cell(long));
        sheet.hyperlinks.push(Hyperlink {
            range: CellRange::parse_a1("D1:D1").unwrap(),
            external_target: Some("https://example.com".into()),
            location: None,
            tooltip: None,
            display: Some("Open".into()),
        });
        assert_eq!(clip_of(sheet), dc * 2.0);
    }

    /// A frozen split is a pane boundary: Excel does not run text across it,
    /// and `span` clamps a pinned start to the frozen extent, so a spill that
    /// crossed the split would be clipped away from where its text sits.
    #[test]
    fn spilling_text_stops_at_a_frozen_split() {
        let long = "a very long label that overflows its cell";
        let dc = geometry::col_chars_to_px(geometry::DEFAULT_COL_WIDTH_CHARS);
        let vp = Viewport {
            x: 0.0,
            y: 0.0,
            width: dc * 6.0,
            height: 100.0,
        };
        let mut styles = Stylesheet::default();
        styles.cell_xfs.push(Xf {
            alignment: Some(Alignment {
                h: Some(HAlign::Right),
                ..Alignment::default()
            }),
            ..Xf::default()
        });
        let mut sheet = Sheet::new("Sheet1");
        sheet.freeze_pane = Some(FreezePane {
            rows: 0,
            cols: 1,
            top_left: CellRef::new(0, 1),
        });
        let mut cell = text_cell(long);
        cell.style = Some(0);
        sheet.set_cell(CellRef::new(0, 1), cell);
        let mut wb = Workbook::default();
        wb.sheets.push(sheet);
        wb.styles = styles;
        let clip = build_display_list(&wb, SheetId(0), &vp)
            .unwrap()
            .commands
            .iter()
            .find_map(|command| match command {
                DrawCmd::Text { text, clip, .. } if &**text == long => Some(*clip),
                _ => None,
            })
            .unwrap();
        assert_eq!(clip.x, dc, "the run must not reach into the frozen column");
    }

    #[test]
    fn text_spills_over_blank_neighbours_and_stops_at_the_next_value() {
        let long = "a very long label that overflows its cell";
        let dc = geometry::col_chars_to_px(geometry::DEFAULT_COL_WIDTH_CHARS);
        let vp = Viewport {
            x: 0.0,
            y: 0.0,
            width: dc * 6.0,
            height: 100.0,
        };
        let clip_of = |sheet: Sheet, styles: Stylesheet| {
            let mut wb = Workbook::default();
            wb.sheets.push(sheet);
            wb.styles = styles;
            let clip = build_display_list(&wb, SheetId(0), &vp)
                .unwrap()
                .commands
                .iter()
                .find_map(|command| match command {
                    DrawCmd::Text { text, clip, .. } if &**text == long => Some(*clip),
                    _ => None,
                })
                .unwrap();
            (clip.x, clip.w)
        };

        let mut open = Sheet::new("Sheet1");
        open.set_cell(CellRef::new(0, 1), text_cell(long));
        assert_eq!(clip_of(open, Stylesheet::default()), (dc, dc * 6.0));

        let mut blocked = Sheet::new("Sheet1");
        blocked.set_cell(CellRef::new(0, 1), text_cell(long));
        blocked.set_cell(CellRef::new(0, 3), num_cell(1.0));
        assert_eq!(clip_of(blocked, Stylesheet::default()), (dc, dc * 2.0));

        let mut merged = Sheet::new("Sheet1");
        merged.set_cell(CellRef::new(0, 1), text_cell(long));
        merged.merges.push(CellRange::parse_a1("D1:E1").unwrap());
        assert_eq!(clip_of(merged, Stylesheet::default()), (dc, dc * 2.0));

        let mut wrapped_styles = Stylesheet::default();
        wrapped_styles.cell_xfs.push(Xf {
            alignment: Some(Alignment {
                wrap_text: true,
                ..Alignment::default()
            }),
            ..Xf::default()
        });
        let mut wrapped = Sheet::new("Sheet1");
        wrapped.set_cell(
            CellRef::new(0, 1),
            Cell {
                style: Some(0),
                ..text_cell(long)
            },
        );
        assert_eq!(clip_of(wrapped, wrapped_styles), (dc, dc));

        let mut numeric = Sheet::new("Sheet1");
        numeric.set_cell(CellRef::new(0, 1), num_cell(123_456_789_012_345.0));
        let mut wb = Workbook::default();
        wb.sheets.push(numeric);
        let clip = build_display_list(&wb, SheetId(0), &vp)
            .unwrap()
            .commands
            .iter()
            .find_map(|command| match command {
                DrawCmd::Text { clip, .. } => Some(*clip),
                _ => None,
            })
            .unwrap();
        assert_eq!((clip.x, clip.w), (dc, dc));
    }

    #[test]
    fn spilling_text_stops_at_a_system_date_of_the_region() {
        let region: FormatConventions = serde_json::from_value(serde_json::json!({
            "decimal": ",", "group": ".", "dates": {
                "language": "de", "shortDate": "dd.mm.yyyy", "longDate": "d. mmmm yyyy",
                "time": "hh:mm:ss"
            }
        }))
        .unwrap();
        let long = "a very long label that overflows its cell";
        let dc = geometry::col_chars_to_px(geometry::DEFAULT_COL_WIDTH_CHARS);
        let vp = Viewport {
            x: 0.0,
            y: 0.0,
            width: dc * 3.0,
            height: 100.0,
        };
        for code in ["[$-F800]", "[$-F400]"] {
            let mut wb = Workbook::default();
            wb.styles.num_fmts.push((164, code.into()));
            wb.styles.cell_xfs.push(Xf {
                num_fmt_id: Some(164),
                ..Xf::default()
            });
            let mut sheet = Sheet::new("Sheet1");
            sheet.set_cell(CellRef::new(0, 0), text_cell(long));
            sheet.set_cell(
                CellRef::new(0, 1),
                Cell {
                    style: Some(0),
                    ..num_cell(46054.0)
                },
            );
            wb.sheets.push(sheet);
            for (conventions, columns) in [(&region, 1.0), (&FormatConventions::default(), 4.0)] {
                let frame = build_frame_with_geometry(
                    &wb,
                    SheetId(0),
                    &vp,
                    &[],
                    &[],
                    |_| -> Result<ChartSpace, _> { unreachable!() },
                    None,
                    None,
                    None,
                    None,
                    conventions,
                    |_, _| CellFormats::new(),
                )
                .unwrap();
                let clip = frame.commands.iter().find_map(|command| match command {
                    DrawCmd::Text { text, clip, .. } if &**text == long => Some(*clip),
                    _ => None,
                });
                assert_eq!(clip.unwrap().w, dc * columns, "{code}");
            }
        }
    }

    #[test]
    fn renders_hyperlink_indication_and_hit_regions() {
        let mut sheet = Sheet::new("Sheet1");
        sheet.set_cell(CellRef::new(0, 0), text_cell("Website"));
        sheet.hyperlinks.push(Hyperlink {
            range: CellRange::parse_a1("A1:B1").unwrap(),
            external_target: Some("https://example.com".into()),
            location: None,
            tooltip: Some("Open site".into()),
            display: None,
        });
        sheet.hyperlinks.push(Hyperlink {
            range: CellRange::parse_a1("C3").unwrap(),
            external_target: None,
            location: Some("Sheet1!A1".into()),
            tooltip: None,
            display: Some("Jump".into()),
        });
        let mut wb = Workbook::default();
        wb.sheets.push(sheet);

        let dl = build_display_list(
            &wb,
            SheetId(0),
            &Viewport {
                x: 0.0,
                y: 0.0,
                width: 400.0,
                height: 120.0,
            },
        )
        .unwrap();

        assert_eq!(dl.hyperlinks.len(), 2);
        assert_eq!(dl.hyperlinks[0].right, 1);
        assert_eq!(dl.hyperlinks[0].tooltip.as_deref(), Some("Open site"));
        let text = dl
            .commands
            .iter()
            .filter_map(|command| match command {
                DrawCmd::Text {
                    text,
                    color,
                    underline,
                    ..
                } => Some((&**text, &**color, *underline)),
                _ => None,
            })
            .collect::<Vec<_>>();
        assert!(text.contains(&("Website", HYPERLINK_COLOR, true)));
        assert!(text.contains(&("Jump", HYPERLINK_COLOR, true)));
    }

    fn screen_text_families(wb: &Workbook) -> Vec<(String, Option<String>)> {
        build_display_list(
            wb,
            SheetId(0),
            &Viewport {
                x: 0.0,
                y: 0.0,
                width: 400.0,
                height: 120.0,
            },
        )
        .unwrap()
        .commands
        .iter()
        .filter_map(|command| match command {
            DrawCmd::Text {
                text, font_family, ..
            } => Some((text.to_string(), font_family.as_deref().map(str::to_owned))),
            _ => None,
        })
        .collect()
    }

    #[test]
    fn screen_text_without_a_family_takes_the_normal_font_or_calibri() {
        let mut sheet = Sheet::new("Sheet1");
        sheet.set_cell(CellRef::new(0, 0), text_cell("Plain"));
        sheet.set_cell(CellRef::new(1, 0), text_cell("Website"));
        sheet.hyperlinks.push(Hyperlink {
            range: CellRange::parse_a1("A2").unwrap(),
            external_target: Some("https://example.com".into()),
            location: None,
            tooltip: None,
            display: None,
        });
        let mut wb = Workbook::default();
        wb.sheets.push(sheet);
        for (text, family) in screen_text_families(&wb) {
            assert_eq!(family.as_deref(), Some("Calibri"), "{text}");
        }
        wb.styles.fonts.push(xlsx_model::styles::Font {
            name: Some("Arial".into()),
            size_pt: Some(10.0),
            ..Default::default()
        });
        wb.styles.cell_xfs.push(xlsx_model::styles::Xf {
            font: Some(0),
            ..Default::default()
        });
        let families = screen_text_families(&wb);
        assert_eq!(families.len(), 2);
        for (text, family) in families {
            assert_eq!(family.as_deref(), Some("Arial"), "{text}");
        }
    }

    #[test]
    fn screen_text_fallback_follows_the_grid_normal_font_and_covers_display_only_links() {
        let mut sheet = Sheet::new("Sheet1");
        sheet.set_cell(CellRef::new(0, 0), text_cell("Plain"));
        sheet.hyperlinks.push(Hyperlink {
            range: CellRange::parse_a1("C3").unwrap(),
            external_target: None,
            location: Some("Sheet1!A1".into()),
            tooltip: None,
            display: Some("Jump".into()),
        });
        let mut wb = Workbook::default();
        wb.sheets.push(sheet);
        wb.styles.fonts.push(xlsx_model::styles::Font {
            name: Some("Arial".into()),
            size_pt: Some(10.0),
            ..Default::default()
        });
        wb.styles.cell_xfs.push(xlsx_model::styles::Xf::default());
        let families = screen_text_families(&wb);
        assert_eq!(families.len(), 2);
        for (text, family) in families {
            assert_eq!(family.as_deref(), Some("Arial"), "{text}");
        }
    }

    #[test]
    fn text_commands_carry_the_font_underline_kind() {
        let kinds = [
            RunUnderline::None,
            RunUnderline::Single,
            RunUnderline::Double,
            RunUnderline::SingleAccounting,
            RunUnderline::DoubleAccounting,
        ];
        let mut sheet = Sheet::new("Sheet1");
        let mut wb = Workbook::default();
        for (index, underline) in kinds.into_iter().enumerate() {
            let index = index as u32;
            sheet.set_cell(
                CellRef::new(index, 0),
                Cell {
                    style: Some(index),
                    ..text_cell(&format!("t{index}"))
                },
            );
            wb.styles.fonts.push(xlsx_model::styles::Font {
                underline,
                ..Default::default()
            });
            wb.styles.cell_xfs.push(xlsx_model::styles::Xf {
                font: Some(index),
                ..Default::default()
            });
        }
        wb.sheets.push(sheet);
        let viewport = Viewport {
            x: 0.0,
            y: 0.0,
            width: 400.0,
            height: 200.0,
        };
        let drawn: Vec<_> = build_display_list(&wb, SheetId(0), &viewport)
            .unwrap()
            .commands
            .into_iter()
            .filter_map(|command| match command {
                DrawCmd::Text {
                    underline,
                    underline_style,
                    ..
                } => Some((underline, underline_style)),
                _ => None,
            })
            .collect();
        assert_eq!(
            drawn,
            [
                (false, None),
                (true, None),
                (true, Some(RunUnderline::Double)),
                (true, Some(RunUnderline::SingleAccounting)),
                (true, Some(RunUnderline::DoubleAccounting)),
            ]
        );
    }

    #[test]
    fn grid_meta_covers_visible_boundaries() {
        let mut wb = Workbook::default();
        wb.sheets.push(Sheet::new("Sheet1"));
        let dc = geometry::col_chars_to_px(geometry::DEFAULT_COL_WIDTH_CHARS);
        let dr = geometry::row_pt_to_px(geometry::DEFAULT_ROW_HEIGHT_PT);

        let vp = Viewport {
            x: dc * 1.5,
            y: dr * 2.5,
            width: dc * 2.0,
            height: dr * 1.0,
        };
        let dl = build_display_list(&wb, SheetId(0), &vp).unwrap();

        assert_eq!(dl.grid.start_col, 1);
        assert_eq!(dl.grid.start_row, 2);
        assert_eq!(dl.grid.col_indices, None);
        assert_eq!(dl.grid.row_indices, None);
        assert_eq!(dl.grid.col_offsets.len(), 4);
        assert_eq!(dl.grid.row_offsets.len(), 3);
        assert!((dl.grid.col_offsets[0] - (dc * 1.0 - vp.x)).abs() < 0.01);
        assert!((dl.grid.row_offsets[0] - (dr * 2.0 - vp.y)).abs() < 0.01);
    }

    #[test]
    fn frozen_tracks_stay_pinned_while_the_body_scrolls() {
        let mut sheet = Sheet::new("Sheet1");
        sheet.freeze_pane = Some(FreezePane::new(1, 1, CellRef::new(4, 3)));
        sheet.set_cell(CellRef::new(0, 0), text_cell("pinned"));
        sheet.set_cell(CellRef::new(4, 3), text_cell("body"));
        let mut wb = Workbook::default();
        wb.sheets.push(sheet);
        let dc = geometry::col_chars_to_px(geometry::DEFAULT_COL_WIDTH_CHARS);
        let dr = geometry::row_pt_to_px(geometry::DEFAULT_ROW_HEIGHT_PT);
        let dl = build_display_list(
            &wb,
            SheetId(0),
            &Viewport {
                x: dc * 2.0,
                y: dr * 3.0,
                width: dc * 3.0,
                height: dr * 3.0,
            },
        )
        .unwrap();

        assert_eq!(dl.grid.start_col, 0);
        assert_eq!(dl.grid.start_row, 0);
        assert_eq!(dl.grid.frozen_cols, Some(1));
        assert_eq!(dl.grid.frozen_rows, Some(1));
        // the divider sits on the trailing edge of the frozen track, in the
        // same viewport pixels the canvas draws it in.
        assert_eq!(dl.grid.divider_x, Some(dc));
        assert_eq!(dl.grid.divider_y, Some(dr));
        // the wasm boundary serializes these camelCase and only when present.
        let wire = serde_json::to_value(&dl).unwrap();
        assert_eq!(wire["grid"]["frozenRows"], serde_json::json!(1));
        assert_eq!(wire["grid"]["frozenCols"], serde_json::json!(1));
        assert_eq!(wire["grid"]["dividerX"], serde_json::json!(dc));
        assert_eq!(wire["grid"]["dividerY"], serde_json::json!(dr));
        assert_eq!(dl.grid.col_indices.as_deref(), Some(&[0, 3, 4, 5][..]));
        assert_eq!(dl.grid.row_indices.as_deref(), Some(&[0, 4, 5, 6][..]));
        assert_eq!(
            dl.grid.col_offsets,
            vec![0.0, dc, dc * 2.0, dc * 3.0, dc * 4.0]
        );
        assert_eq!(
            dl.grid.row_offsets,
            vec![0.0, dr, dr * 2.0, dr * 3.0, dr * 4.0]
        );

        let clips = dl
            .commands
            .iter()
            .filter_map(|command| match command {
                DrawCmd::Text { text, clip, .. } => Some((&**text, *clip)),
                _ => None,
            })
            .collect::<Vec<_>>();
        assert_eq!(
            clips[0],
            (
                "pinned",
                Rect {
                    x: 0.0,
                    y: 0.0,
                    w: dc,
                    h: dr
                }
            )
        );
        assert_eq!(
            clips[1],
            (
                "body",
                Rect {
                    x: dc,
                    y: dr,
                    w: dc * 3.0,
                    h: dr
                }
            )
        );
        assert!(dl.commands.iter().any(|command| matches!(
            command,
            DrawCmd::Line { x1, x2, width, color, .. }
                if *x1 == dc && *x2 == dc && *width == PANE_DIVIDER_WIDTH
                    && &**color == PANE_DIVIDER_COLOR
        )));
        assert!(dl.commands.iter().any(|command| matches!(
            command,
            DrawCmd::Line { y1, y2, width, color, .. }
                if *y1 == dr && *y2 == dr && *width == PANE_DIVIDER_WIDTH
                    && &**color == PANE_DIVIDER_COLOR
        )));
    }

    #[test]
    fn frozen_rows_keep_stored_heights_under_a_declared_default() {
        let mut sheet = Sheet::new("Sheet1");
        sheet.format.default_row_height_pt = Some(15.0);
        sheet.row_heights = [(0, 15.0), (1, 24.0)].into();
        sheet.freeze_pane = Some(FreezePane::new(2, 0, CellRef::new(2, 0)));
        sheet.set_cell(CellRef::new(2, 0), text_cell("body"));
        let mut wb = Workbook::default();
        wb.sheets.push(sheet);

        let dl = build_display_list(
            &wb,
            SheetId(0),
            &Viewport {
                x: 0.0,
                y: 0.0,
                width: 200.0,
                height: 100.0,
            },
        )
        .unwrap();

        let band_height = 20.0 + 32.0;
        assert_eq!(dl.grid.frozen_rows, Some(2));
        assert_eq!(
            &dl.grid.row_offsets[..4],
            &[0.0, 20.0, band_height, band_height + 20.0]
        );
        assert_eq!(dl.grid.divider_y, Some(band_height));
        assert!(dl.commands.iter().any(|command| matches!(
            command,
            DrawCmd::Text { text, clip, .. } if &**text == "body" && clip.y == band_height
        )));
    }

    #[test]
    fn track_sizes_ignore_the_frozen_clip() {
        let mut sheet = Sheet::new("Sheet1");
        sheet.col_widths.insert(0, 30.0);
        sheet.freeze_pane = Some(FreezePane::new(1, 1, CellRef::new(2, 2)));
        sheet.set_cell(CellRef::new(1, 1), text_cell("x"));
        let mut wb = Workbook::default();
        wb.sheets.push(sheet);

        let dc = geometry::col_chars_to_px(geometry::DEFAULT_COL_WIDTH_CHARS);
        let dr = geometry::row_pt_to_px(geometry::DEFAULT_ROW_HEIGHT_PT);
        let frozen_w = geometry::col_chars_to_px(30.0);
        let dl = build_display_list(
            &wb,
            SheetId(0),
            &Viewport {
                x: 20.0,
                y: 5.0,
                width: 400.0,
                height: 300.0,
            },
        )
        .unwrap();

        // the frozen pane clips the body tracks' start in the offset arrays...
        assert!((dl.grid.col_sizes[0] - frozen_w).abs() < 0.01);
        assert!((dl.grid.col_sizes[1] - dc).abs() < 0.01);
        assert!((dl.grid.row_sizes[0] - dr).abs() < 0.01);
        assert!((dl.grid.row_sizes[1] - dr).abs() < 0.01);
        assert!(dl.grid.col_offsets[2] - dl.grid.col_offsets[1] < dc - 1.0);
        assert!(dl.grid.row_offsets[2] - dl.grid.row_offsets[1] < dr - 1.0);

        // ...while the sizes report the full track extent.
        assert_eq!(dl.grid.col_sizes.len(), dl.grid.col_offsets.len() - 1);
        assert_eq!(dl.grid.row_sizes.len(), dl.grid.row_offsets.len() - 1);

        // the wire serializes the size arrays camelCase.
        let wire = serde_json::to_value(&dl).unwrap();
        assert!(wire["grid"]["colSizes"][1].as_f64().unwrap() > (dc - 1.0) as f64);
        assert!(wire["grid"]["rowSizes"][1].as_f64().unwrap() > (dr - 1.0) as f64);
    }

    #[test]
    fn unfrozen_frames_emit_no_freeze_metadata() {
        let mut sheet = Sheet::new("Sheet1");
        sheet.set_cell(CellRef::new(0, 0), text_cell("body"));
        let mut wb = Workbook::default();
        wb.sheets.push(sheet);
        let dl = build_display_list(
            &wb,
            SheetId(0),
            &Viewport {
                x: 0.0,
                y: 0.0,
                width: 400.0,
                height: 200.0,
            },
        )
        .unwrap();

        assert_eq!(dl.grid.frozen_rows, None);
        assert_eq!(dl.grid.frozen_cols, None);
        assert_eq!(dl.grid.divider_x, None);
        assert_eq!(dl.grid.divider_y, None);
        let wire = serde_json::to_value(&dl).unwrap();
        for field in ["frozenRows", "frozenCols", "dividerX", "dividerY"] {
            assert!(wire["grid"].get(field).is_none(), "{field} must be absent");
        }
    }

    #[test]
    fn merges_starting_in_hidden_frozen_tracks_draw_in_the_body() {
        for (hide_row, hide_col) in [(true, false), (false, true), (true, true)] {
            let mut sheet = Sheet::new("Sheet1");
            sheet.freeze_pane = Some(FreezePane::new(
                if hide_row { 3 } else { 0 },
                if hide_col { 3 } else { 0 },
                CellRef::new(3, 3),
            ));
            for index in 1..3 {
                if hide_row {
                    sheet.row_heights.insert(index, 0.0);
                }
                if hide_col {
                    sheet.col_widths.insert(index, 0.0);
                }
            }
            sheet
                .merges
                .push(CellRange::new(CellRef::new(1, 1), CellRef::new(4, 4)));
            sheet.set_cell(CellRef::new(1, 1), text_cell("merged"));
            let mut wb = Workbook::default();
            wb.sheets.push(sheet);
            let geom = GridGeometry::new(&wb.sheets[0], &wb.styles);

            for scroll in [0.0, 0.25] {
                let dl = build_display_list(
                    &wb,
                    SheetId(0),
                    &Viewport {
                        x: scroll,
                        y: scroll,
                        width: 800.0,
                        height: 600.0,
                    },
                )
                .unwrap();
                let clips = dl
                    .commands
                    .iter()
                    .filter_map(|command| match command {
                        DrawCmd::Text { text, clip, .. } => Some((&**text, *clip)),
                        _ => None,
                    })
                    .collect::<Vec<_>>();
                let x = geom.col_x(1) - if hide_col { 0.0 } else { scroll };
                let y = geom.row_y(1) - if hide_row { 0.0 } else { scroll };
                assert_eq!(
                    clips,
                    vec![(
                        "merged",
                        Rect {
                            x,
                            y,
                            w: geom.col_x(5) - scroll - x,
                            h: geom.row_y(5) - scroll - y,
                        }
                    )]
                );
            }
        }
    }

    fn ghost(row: u32, col: u32, old: &str, new: &str) -> GhostEdit {
        ghost_with_alignment_value(
            row,
            col,
            old,
            new,
            CellValue::Text {
                value: new.to_string(),
            },
        )
    }

    fn ghost_with_alignment_value(
        row: u32,
        col: u32,
        old: &str,
        new: &str,
        alignment_value: CellValue,
    ) -> GhostEdit {
        GhostEdit {
            row,
            col,
            old_text: old.into(),
            new_text: new.into(),
            alignment_value,
        }
    }

    fn text_cmds(dl: &DisplayList) -> Vec<(&str, &str, bool, Align)> {
        dl.commands
            .iter()
            .filter_map(|c| match c {
                DrawCmd::Text {
                    text,
                    color,
                    strike,
                    align,
                    ..
                } => Some((&**text, &**color, *strike, *align)),
                _ => None,
            })
            .collect()
    }

    fn ghost_flags(dl: &DisplayList) -> Vec<bool> {
        dl.commands
            .iter()
            .filter_map(|c| match c {
                DrawCmd::Text { ghost, .. } => Some(*ghost),
                _ => None,
            })
            .collect()
    }

    #[test]
    fn ghost_pair_prefers_old_then_new_on_one_line() {
        let mut sheet = Sheet::new("Sheet1");
        sheet.set_cell(CellRef::new(0, 0), num_cell(10.0));
        let mut wb = Workbook::default();
        wb.sheets.push(sheet);

        let vp = Viewport {
            x: 0.0,
            y: 0.0,
            width: 200.0,
            height: 60.0,
        };
        let dl = build_display_list_with_ghosts(&wb, SheetId(0), &vp, &[ghost(0, 0, "10", "42")])
            .unwrap();

        let texts = text_cmds(&dl);
        assert_eq!(texts.len(), 2);
        assert_eq!(texts[0], ("10", GHOST_DEL_COLOR, true, Align::Left));
        assert_eq!(texts[1], ("42", GHOST_INS_COLOR, false, Align::Left));
        assert_eq!(ghost_flags(&dl), vec![false, true]);

        let lines: Vec<(f32, f32, f32)> = dl
            .commands
            .iter()
            .filter_map(|c| match c {
                DrawCmd::Text {
                    x, y, font_size, ..
                } => Some((*x, *y, *font_size)),
                _ => None,
            })
            .collect();
        assert!(lines[0].0 < lines[1].0);
        assert_eq!(lines[0].1, lines[1].1);
        assert_eq!((lines[0].2, lines[1].2), (FONT_SIZE_PT, FONT_SIZE_PT));
    }

    #[test]
    fn ghost_insertion_paints_green_only() {
        let mut wb = Workbook::default();
        wb.sheets.push(Sheet::new("Sheet1"));

        let vp = Viewport {
            x: 0.0,
            y: 0.0,
            width: 200.0,
            height: 60.0,
        };
        let dl = build_display_list_with_ghosts(
            &wb,
            SheetId(0),
            &vp,
            &[ghost_with_alignment_value(
                1,
                1,
                "",
                "7",
                CellValue::Number { value: 7.0 },
            )],
        )
        .unwrap();

        let texts = text_cmds(&dl);
        assert_eq!(texts, vec![("7", GHOST_INS_COLOR, false, Align::Right)]);
        assert_eq!(ghost_flags(&dl), vec![true]);
        let (x, clip) = dl
            .commands
            .iter()
            .find_map(|command| match command {
                DrawCmd::Text { x, clip, .. } => Some((*x, *clip)),
                _ => None,
            })
            .unwrap();
        assert_eq!(x, clip.x + clip.w - TEXT_PAD_PX);
    }

    #[test]
    fn single_ghosts_honor_explicit_alignment_and_deleted_value_type() {
        let mut wb = Workbook::default();
        let style = wb
            .styles
            .intern_cell_format(&xlsx_model::CellFormat {
                alignment: xlsx_model::Alignment {
                    h: Some(HAlign::Left),
                    ..xlsx_model::Alignment::default()
                },
                ..xlsx_model::CellFormat::default()
            })
            .unwrap()
            .unwrap();
        let mut sheet = Sheet::new("Sheet1");
        sheet.set_cell(
            CellRef::new(0, 0),
            Cell {
                style: Some(style),
                ..Cell::default()
            },
        );
        sheet.set_cell(CellRef::new(1, 0), num_cell(7.0));
        wb.sheets.push(sheet);

        let dl = build_display_list_with_ghosts(
            &wb,
            SheetId(0),
            &Viewport {
                x: 0.0,
                y: 0.0,
                width: 200.0,
                height: 60.0,
            },
            &[
                ghost_with_alignment_value(0, 0, "", "7", CellValue::Number { value: 7.0 }),
                ghost_with_alignment_value(1, 0, "7", "", CellValue::Number { value: 7.0 }),
            ],
        )
        .unwrap();

        assert_eq!(
            text_cmds(&dl),
            vec![
                ("7", GHOST_INS_COLOR, false, Align::Left),
                ("7", GHOST_DEL_COLOR, true, Align::Right),
            ]
        );
    }

    #[test]
    fn stacked_ghost_pair_puts_new_value_on_top() {
        let mut sheet = Sheet::new("Sheet1");
        sheet.set_cell(CellRef::new(0, 0), text_cell("previous long value"));
        let mut wb = Workbook::default();
        wb.sheets.push(sheet);

        let vp = Viewport {
            x: 0.0,
            y: 0.0,
            width: 200.0,
            height: 60.0,
        };
        let dl = build_display_list_with_ghosts(
            &wb,
            SheetId(0),
            &vp,
            &[ghost(0, 0, "previous long value", "replacement long value")],
        )
        .unwrap();

        let texts = text_cmds(&dl);
        assert_eq!(texts.len(), 2);
        assert!(texts[0].0.ends_with('…') && !texts[0].2);
        assert!(texts[1].0.ends_with('…') && texts[1].2);
        assert_eq!((texts[0].3, texts[1].3), (Align::Left, Align::Left));

        let lines: Vec<_> = dl
            .commands
            .iter()
            .filter_map(|c| match c {
                DrawCmd::Text { y, font_size, .. } => Some((*y, *font_size)),
                _ => None,
            })
            .collect();
        assert!(lines[0].0 < lines[1].0);
        assert_eq!(lines[0].1, lines[1].1);
        assert!(lines[0].1 < FONT_SIZE_PT);
        assert!(lines[0].1 >= FONT_SIZE_PT * GHOST_MIN_SCALE);
    }

    fn default_cell_ghost_texts(old: &str, new: &str) -> Vec<String> {
        let mut sheet = Sheet::new("Sheet1");
        sheet.set_cell(CellRef::new(0, 0), text_cell(old));
        let mut wb = Workbook::default();
        wb.sheets.push(sheet);

        let vp = Viewport {
            x: 0.0,
            y: 0.0,
            width: 200.0,
            height: 60.0,
        };
        let dl =
            build_display_list_with_ghosts(&wb, SheetId(0), &vp, &[ghost(0, 0, old, new)]).unwrap();
        text_cmds(&dl)
            .into_iter()
            .map(|(text, ..)| text.to_string())
            .collect()
    }

    #[test]
    fn stacked_ghost_exactly_filling_a_default_column_stays_whole() {
        let texts = default_cell_ghost_texts("$1,000.00", "$2,000.00");
        assert_eq!(texts, vec!["$2,000.00", "$1,000.00"]);
    }

    #[test]
    fn stacked_ghost_one_char_past_a_default_column_is_shortened() {
        let texts = default_cell_ghost_texts("$1,000.00", "$20,000.00");
        assert_eq!(texts.len(), 2);
        assert!(texts[0].ends_with('…'));
        assert_eq!(texts[1], "$1,000.00");
    }

    #[test]
    fn short_rows_shrink_stacked_ghosts_without_overlap() {
        let mut sheet = Sheet::new("Sheet1");
        sheet.row_heights.insert(0, 7.5);
        sheet.set_cell(CellRef::new(0, 0), num_cell(10.0));
        let mut wb = Workbook::default();
        wb.sheets.push(sheet);

        let vp = Viewport {
            x: 0.0,
            y: 0.0,
            width: 200.0,
            height: 80.0,
        };
        let dl = build_display_list_with_ghosts(
            &wb,
            SheetId(0),
            &vp,
            &[ghost(0, 0, "previous", "replacement")],
        )
        .unwrap();

        let lines: Vec<(f32, f32)> = dl
            .commands
            .iter()
            .filter_map(|c| match c {
                DrawCmd::Text { y, font_size, .. } => Some((*y, *font_size)),
                _ => None,
            })
            .collect();
        let texts = text_cmds(&dl);
        assert!(!texts[0].2 && texts[1].2);
        assert_eq!(lines.len(), 2);
        assert_eq!(
            (lines[0].1, lines[1].1),
            (
                FONT_SIZE_PT * GHOST_MIN_SCALE,
                FONT_SIZE_PT * GHOST_MIN_SCALE
            )
        );
        assert!(
            lines[1].0 - lines[0].0
                >= FONT_SIZE_PT * GHOST_MIN_SCALE * (ASCENT_RATIO + DESCENT_RATIO) - 0.01
        );
    }

    #[test]
    fn equal_formatted_values_keep_the_committed_cell_text() {
        let mut sheet = Sheet::new("Sheet1");
        sheet.set_cell(CellRef::new(0, 0), num_cell(4855.0));
        let mut wb = Workbook::default();
        wb.sheets.push(sheet);

        let vp = Viewport {
            x: 0.0,
            y: 0.0,
            width: 200.0,
            height: 60.0,
        };
        let dl =
            build_display_list_with_ghosts(&wb, SheetId(0), &vp, &[ghost(0, 0, "4855", "4855")])
                .unwrap();

        assert_eq!(
            text_cmds(&dl),
            vec![("4855", TEXT_COLOR, false, Align::Right)]
        );
        assert_eq!(ghost_flags(&dl), vec![false]);
        assert_eq!(
            dl.commands
                .iter()
                .filter(|command| matches!(command, DrawCmd::FillRect { .. }))
                .count(),
            1
        );
    }

    #[test]
    fn ghost_runs_carry_revision_highlights_and_new_underline() {
        let mut sheet = Sheet::new("Sheet1");
        sheet.set_cell(CellRef::new(0, 0), num_cell(10.0));
        let mut wb = Workbook::default();
        wb.sheets.push(sheet);
        let dl = build_display_list_with_ghosts(
            &wb,
            SheetId(0),
            &Viewport {
                x: 0.0,
                y: 0.0,
                width: 200.0,
                height: 60.0,
            },
            &[ghost(0, 0, "10", "42")],
        )
        .unwrap();
        let styles: Vec<_> = dl
            .commands
            .iter()
            .filter_map(|command| match command {
                DrawCmd::Text {
                    highlight,
                    dashed_underline,
                    ..
                } => Some((highlight.as_deref(), *dashed_underline)),
                _ => None,
            })
            .collect();
        assert_eq!(
            styles,
            vec![
                (Some(GHOST_DEL_HIGHLIGHT), false),
                (Some(GHOST_INS_HIGHLIGHT), true)
            ]
        );
    }

    #[test]
    fn merge_anchor_draws_covered_cells_skip() {
        let mut sheet = Sheet::new("Sheet1");
        sheet
            .merges
            .push(CellRange::new(CellRef::new(0, 0), CellRef::new(0, 1)));
        sheet.set_cell(CellRef::new(0, 0), text_cell("merged"));
        sheet.set_cell(CellRef::new(0, 1), text_cell("covered"));
        let mut wb = Workbook::default();
        wb.sheets.push(sheet);

        let vp = Viewport {
            x: 0.0,
            y: 0.0,
            width: 400.0,
            height: 100.0,
        };
        let dl = build_display_list(&wb, SheetId(0), &vp).unwrap();

        let texts: Vec<_> = dl
            .commands
            .iter()
            .filter_map(|c| match c {
                DrawCmd::Text { text, clip, .. } => Some((text.clone(), *clip)),
                _ => None,
            })
            .collect();
        assert_eq!(texts.len(), 1);
        assert_eq!(&*texts[0].0, "merged");
        let dc = geometry::col_chars_to_px(geometry::DEFAULT_COL_WIDTH_CHARS);
        assert!((texts[0].1.w - dc * 2.0).abs() < 0.01);
    }

    #[test]
    fn hyperlink_index_matches_a_linear_scan() {
        let link = |a1: &str, tag: &str| Hyperlink {
            range: CellRange::parse_a1(a1).unwrap(),
            external_target: Some(tag.to_string()),
            location: None,
            tooltip: None,
            display: None,
        };
        let links = vec![
            link("B2:D4", "wide"),
            link("C3", "nested"),
            link("A1:A200", "tall"),
            link("D4:E4", "dup"),
            link("B2:D4", "dup2"),
        ];
        let index = HyperlinkIndex::new(&links);
        for row in 0..6u32 {
            for col in 0..6u32 {
                let at = CellRef::new(row, col);
                let want = links
                    .iter()
                    .find(|l| l.range.contains(at))
                    .and_then(|l| l.external_target.as_deref());
                let got = index.at(at).and_then(|l| l.external_target.as_deref());
                assert_eq!(got, want, "at {at:?}");
            }
        }
    }

    #[test]
    fn hyperlink_index_over_budget_falls_back_to_scan() {
        let link = |a1: &str, tag: &str| Hyperlink {
            range: CellRange::parse_a1(a1).unwrap(),
            external_target: Some(tag.to_string()),
            location: None,
            tooltip: None,
            display: None,
        };
        let mut links = Vec::new();
        let rows = LINK_ROW_CAP - 1;
        for i in 0..(LINK_ENTRY_CAP / rows as usize) as u32 {
            let top = i * rows + 1;
            links.push(link(&format!("A{top}:B{}", top + rows - 1), "in"));
        }
        links.push(link("C1:C5", "spill"));
        let index = HyperlinkIndex::new(&links);
        assert!(index.scanned.contains(&((links.len() - 1) as u32)));
        assert_eq!(
            index
                .at(CellRef::new(0, 2))
                .and_then(|l| l.external_target.as_deref()),
            Some("spill")
        );
        assert_eq!(
            index
                .at(CellRef::new(0, 0))
                .and_then(|l| l.external_target.as_deref()),
            Some("in")
        );
    }

    #[test]
    fn merge_index_matches_linear_scan() {
        let range = |r1: u32, c1: u32, r2: u32, c2: u32| CellRange {
            start: CellRef::new(r1, c1),
            end: CellRef::new(r2, c2),
        };
        let merges = [
            range(2, 0, 65, 3),    // MERGE_ROW_CAP - 1 rows tall: indexed
            range(10, 5, 74, 8),   // MERGE_ROW_CAP rows tall: scanned
            range(30, 1, 40, 2),   // nested inside the indexed merge's rows
            range(50, 6, 60, 7),   // nested inside the scanned merge
            range(100, 0, 50, 5),  // inverted: never covers
            range(200, 0, 210, 2), // below a narrow hint
        ];
        let linear = |at: CellRef| merges.iter().find(|m| m.contains(at)).copied();
        for hint in [0u32..=120, 60..=70, 205..=205, RangeInclusive::new(1, 0)] {
            let index = MergeIndex::new(&merges, hint.clone());
            for row in hint.clone() {
                for col in 0u32..10 {
                    let at = CellRef::new(row, col);
                    assert_eq!(index.covering(at), linear(at), "{at:?} hint {hint:?}");
                }
            }
            for merge in &merges {
                if hint.contains(&merge.start.row) {
                    assert_eq!(
                        index.covering(merge.start),
                        linear(merge.start),
                        "anchor {:?} hint {hint:?}",
                        merge.start
                    );
                }
            }
        }
    }

    fn rotated_dl(rotation: Option<u16>) -> DisplayList {
        rotated_alignment_dl(
            Alignment {
                text_rotation: rotation,
                ..Alignment::default()
            },
            10.0,
            60.0,
        )
    }

    fn rotated_alignment_dl(alignment: Alignment, width: f64, height: f64) -> DisplayList {
        let mut wb = Workbook::default();
        wb.styles.cell_xfs.push(Xf {
            alignment: Some(alignment),
            ..Xf::default()
        });
        let mut sheet = Sheet::new("Sheet1");
        sheet.col_widths.insert(0, width);
        sheet.row_heights.insert(0, height);
        let mut cell = text_cell("Header");
        cell.style = Some(0);
        sheet.set_cell(CellRef::new(0, 0), cell);
        wb.sheets.push(sheet);
        build_display_list(
            &wb,
            SheetId(0),
            &Viewport {
                x: 0.0,
                y: 0.0,
                width: 400.0,
                height: 400.0,
            },
        )
        .unwrap()
    }

    fn only_text(dl: &DisplayList) -> &DrawCmd {
        dl.commands
            .iter()
            .find(|c| matches!(c, DrawCmd::Text { text, .. } if &**text == "Header"))
            .unwrap()
    }

    #[test]
    fn vertical_header_alignment_uses_padded_edges() {
        for (horizontal, expected) in [
            (None, Align::Right),
            (Some(HAlign::General), Align::Right),
            (Some(HAlign::Left), Align::Left),
            (Some(HAlign::Center), Align::Center),
            (Some(HAlign::Right), Align::Right),
        ] {
            for vertical in [
                None,
                Some(VAlign::Top),
                Some(VAlign::Center),
                Some(VAlign::Bottom),
            ] {
                let dl = rotated_alignment_dl(
                    Alignment {
                        h: horizontal,
                        v: vertical,
                        text_rotation: Some(90),
                        ..Alignment::default()
                    },
                    3.54296875,
                    213.5,
                );
                let DrawCmd::Text {
                    align,
                    rotation_box,
                    clip,
                    ..
                } = only_text(&dl)
                else {
                    panic!("text")
                };
                assert_eq!(*align, expected, "{horizontal:?} {vertical:?}");
                let bounds = rotation_box.unwrap();
                assert_eq!(bounds.x, clip.x + 2.0);
                assert_eq!(bounds.w, clip.w - 4.0);
                assert_eq!(bounds.y, clip.y);
                let bottom_pad = if matches!(vertical, None | Some(VAlign::Bottom)) {
                    2.0
                } else {
                    0.0
                };
                assert_eq!(bounds.h, clip.h - bottom_pad);
            }
        }
    }

    #[test]
    fn other_rotations_keep_their_general_text_alignment() {
        for rotation in [None, Some(0), Some(45), Some(135), Some(180), Some(255)] {
            let dl = rotated_dl(rotation);
            let DrawCmd::Text { align, .. } = only_text(&dl) else {
                panic!("text")
            };
            assert_eq!(*align, Align::Left, "{rotation:?}");
        }
    }

    #[test]
    fn rotated_cell_emits_rotation_and_cell_box() {
        let dl = rotated_dl(Some(90));
        let cmd = only_text(&dl);
        let DrawCmd::Text {
            rotation_deg,
            rotation_box,
            rotation_valign,
            stacked,
            clip,
            x,
            y,
            ..
        } = cmd
        else {
            panic!("text")
        };
        assert_eq!(*rotation_deg, Some(90.0));
        assert!(!stacked);
        assert_eq!(*rotation_valign, Some(TextValign::Bottom));
        let cell_box = (*rotation_box).unwrap();
        assert_eq!(cell_box.x, 2.0);
        assert_eq!(cell_box.y, 0.0);
        assert_eq!(cell_box.w, geometry::col_chars_to_px(10.0) - 4.0);
        assert_eq!(cell_box.h, geometry::row_pt_to_px(60.0) - 2.0);
        assert_eq!(clip.x, 0.0);
        assert_eq!(clip.y, 0.0);
        assert_eq!(clip.w, cell_box.w + 4.0);
        assert_eq!(clip.h, cell_box.h + 2.0);
        assert_eq!(*x, clip.x + clip.w / 2.0);
        assert_eq!(*y, clip.y + clip.h / 2.0);
        let json = serde_json::to_value(cmd).unwrap();
        assert_eq!(json["rotationDeg"], 90.0);
        assert_eq!(json["rotationBox"]["w"], cell_box.w as f64);
    }

    #[test]
    fn rotated_number_keeps_fitted_layout_along_its_direction() {
        let mut wb = Workbook::default();
        wb.styles.cell_xfs.push(Xf {
            alignment: Some(Alignment {
                text_rotation: Some(90),
                ..Alignment::default()
            }),
            ..Xf::default()
        });
        let mut sheet = Sheet::new("Sheet1");
        sheet.col_widths.insert(0, 10.0);
        sheet.row_heights.insert(0, 15.0);
        let mut cell = num_cell(1234567890.0);
        cell.style = Some(0);
        sheet.set_cell(CellRef::new(0, 0), cell);
        wb.sheets.push(sheet);
        let dl = build_display_list(
            &wb,
            SheetId(0),
            &Viewport {
                x: 0.0,
                y: 0.0,
                width: 400.0,
                height: 200.0,
            },
        )
        .unwrap();
        let cmd = dl
            .commands
            .iter()
            .find(|c| matches!(c, DrawCmd::Text { .. }))
            .unwrap();
        let DrawCmd::Text {
            rotation_deg,
            number_format,
            rotation_box,
            ..
        } = cmd
        else {
            panic!("text")
        };
        assert_eq!(*rotation_deg, Some(90.0));
        let layout = number_format
            .as_ref()
            .expect("rotated number keeps its layout");
        assert!(layout.overflow);
        let cell_h = rotation_box.unwrap().h;
        assert!(
            (layout.width - cell_h).abs() < 0.01,
            "{} vs {cell_h}",
            layout.width
        );
        assert_eq!(layout.left, 0.0);
    }

    #[test]
    fn stacked_number_keeps_its_unrotated_fitted_layout() {
        let mut wb = Workbook::default();
        wb.styles.cell_xfs.push(Xf {
            alignment: Some(Alignment {
                text_rotation: Some(255),
                ..Alignment::default()
            }),
            ..Xf::default()
        });
        let mut sheet = Sheet::new("Sheet1");
        sheet.col_widths.insert(0, 4.0);
        sheet.row_heights.insert(0, 45.0);
        let mut cell = num_cell(1234567890.0);
        cell.style = Some(0);
        sheet.set_cell(CellRef::new(0, 0), cell);
        wb.sheets.push(sheet);
        let dl = build_display_list(
            &wb,
            SheetId(0),
            &Viewport {
                x: 0.0,
                y: 0.0,
                width: 400.0,
                height: 200.0,
            },
        )
        .unwrap();
        let DrawCmd::Text {
            stacked,
            rotation_box,
            number_format,
            ..
        } = dl
            .commands
            .iter()
            .find(|c| matches!(c, DrawCmd::Text { .. }))
            .unwrap()
        else {
            panic!("text")
        };
        assert!(!stacked);
        assert!(rotation_box.is_none());
        assert!(number_format.as_ref().is_some_and(|layout| layout.overflow));
    }

    #[test]
    fn rotation_135_maps_to_clockwise_45() {
        let dl = rotated_dl(Some(135));
        let DrawCmd::Text { rotation_deg, .. } = only_text(&dl) else {
            panic!("text")
        };
        assert_eq!(*rotation_deg, Some(-45.0));
    }

    #[test]
    fn rotation_255_emits_stacked() {
        let dl = rotated_dl(Some(255));
        let DrawCmd::Text {
            rotation_deg,
            stacked,
            rotation_box,
            ..
        } = only_text(&dl)
        else {
            panic!("text")
        };
        assert_eq!(*rotation_deg, None);
        assert!(stacked);
        assert!(rotation_box.is_some());
    }

    #[test]
    fn rotation_zero_and_none_emit_nothing_new() {
        for rotation in [Some(0), None, Some(181), Some(254)] {
            let dl = rotated_dl(rotation);
            let cmd = only_text(&dl);
            let DrawCmd::Text {
                rotation_deg,
                rotation_box,
                rotation_valign,
                stacked,
                ..
            } = cmd
            else {
                panic!("text")
            };
            assert_eq!(*rotation_deg, None, "{rotation:?}");
            assert_eq!(*rotation_box, None, "{rotation:?}");
            assert_eq!(*rotation_valign, None, "{rotation:?}");
            assert!(!stacked, "{rotation:?}");
            let json = serde_json::to_value(cmd).unwrap();
            assert!(json.get("rotationDeg").is_none(), "{rotation:?}");
            assert!(json.get("rotationBox").is_none(), "{rotation:?}");
            assert!(json.get("stacked").is_none(), "{rotation:?}");
        }
    }

    #[test]
    fn rotated_text_in_print_mode_carries_rotation() {
        let mut wb = Workbook::default();
        wb.styles.cell_xfs.push(Xf {
            alignment: Some(Alignment {
                text_rotation: Some(90),
                ..Alignment::default()
            }),
            ..Xf::default()
        });
        let mut sheet = Sheet::new("Sheet1");
        sheet.col_widths.insert(0, 10.0);
        sheet.row_heights.insert(0, 60.0);
        let mut cell = text_cell("Header");
        cell.style = Some(0);
        sheet.set_cell(CellRef::new(0, 0), cell);
        wb.sheets.push(sheet);
        let metrics = PrintMetrics {
            dpi: 72.0,
            max_digit_width: 6.0,
            default_row_height_pt: 14.0,
            default_column_width: None,
            font_size_pt: 11.0,
            font_family: "Calibri".into(),
            font_ascent: 10.0,
            font_descent: 3.0,
        };
        let dl = build_print_display_list_with_charts(
            &wb,
            SheetId(0),
            &Viewport {
                x: 0.0,
                y: 0.0,
                width: 400.0,
                height: 200.0,
            },
            &metrics,
            true,
            &[],
            |_| {
                Err::<std::sync::Arc<ooxml_drawingml::chart::ChartSpace>, _>(
                    RenderError::ChartSourceUnavailable {
                        part: "chart".into(),
                    },
                )
            },
        )
        .unwrap();
        let DrawCmd::Text {
            rotation_deg,
            rotation_box,
            stacked,
            ..
        } = only_text(&dl)
        else {
            panic!("text")
        };
        assert_eq!(*rotation_deg, Some(90.0));
        assert!(!stacked);
        let bounds = rotation_box.unwrap();
        assert!((bounds.x - 2.0 * 96.0 / metrics.dpi).abs() < 0.001);
        assert!(
            (bounds.w - (metrics.column_pixels(10.0) - 4.0 * 96.0 / metrics.dpi)).abs() < 0.001
        );
        assert!((bounds.h - (80.0 - 3.0 * 96.0 / metrics.dpi)).abs() < 0.001);
    }

    #[test]
    fn indent_shifts_left_aligned_text_and_general_text_ignores_it() {
        let label = "of which: manufacturing";
        let dc = geometry::col_chars_to_px(geometry::DEFAULT_COL_WIDTH_CHARS);
        let vp = Viewport {
            x: 0.0,
            y: 0.0,
            width: dc * 4.0,
            height: 100.0,
        };
        let mut wb = Workbook::default();
        wb.styles.cell_xfs.push(Xf::default());
        wb.styles.cell_xfs.push(Xf {
            alignment: Some(Alignment {
                h: Some(HAlign::Left),
                indent: Some(2),
                ..Alignment::default()
            }),
            ..Xf::default()
        });
        wb.styles.cell_xfs.push(Xf {
            alignment: Some(Alignment {
                indent: Some(2),
                ..Alignment::default()
            }),
            ..Xf::default()
        });
        let mut sheet = Sheet::new("Sheet1");
        sheet.set_cell(CellRef::new(0, 0), text_cell(label));
        sheet.set_cell(
            CellRef::new(1, 0),
            Cell {
                style: Some(1),
                ..text_cell(label)
            },
        );
        sheet.set_cell(
            CellRef::new(2, 0),
            Cell {
                style: Some(2),
                ..text_cell(label)
            },
        );
        wb.sheets.push(sheet);

        let dl = build_display_list(&wb, SheetId(0), &vp).unwrap();
        let texts: Vec<(f32, Rect)> = dl
            .commands
            .iter()
            .filter_map(|cmd| match cmd {
                DrawCmd::Text { x, clip, .. } => Some((*x, *clip)),
                _ => None,
            })
            .collect();
        assert_eq!(texts.len(), 3);
        assert_eq!(texts[1].0, texts[0].0 + 2.0 * 9.0);
        assert_eq!(texts[2].0, texts[0].0);
        assert_eq!(texts[1].1.w, texts[0].1.w);
        assert_eq!(texts[2].1.w, texts[0].1.w);
    }

    #[test]
    fn indent_shifts_right_aligned_number_left() {
        let vp = Viewport {
            x: 0.0,
            y: 0.0,
            width: 200.0,
            height: 100.0,
        };
        let mut wb = Workbook::default();
        wb.styles.cell_xfs.push(Xf::default());
        wb.styles.cell_xfs.push(Xf {
            alignment: Some(Alignment {
                h: Some(HAlign::Right),
                indent: Some(1),
                ..Alignment::default()
            }),
            ..Xf::default()
        });
        let mut sheet = Sheet::new("Sheet1");
        sheet.set_cell(CellRef::new(0, 0), num_cell(42.0));
        sheet.set_cell(
            CellRef::new(1, 0),
            Cell {
                style: Some(1),
                ..num_cell(42.0)
            },
        );
        wb.sheets.push(sheet);

        let dl = build_display_list(&wb, SheetId(0), &vp).unwrap();
        let nums: Vec<(f32, NumberFormatLayout)> = dl
            .commands
            .iter()
            .filter_map(|cmd| match cmd {
                DrawCmd::Text {
                    x,
                    number_format: Some(layout),
                    ..
                } => Some((*x, layout.clone())),
                _ => None,
            })
            .collect();
        assert_eq!(nums.len(), 2);
        assert_eq!(nums[1].0, nums[0].0 - 9.0);
        assert_eq!(nums[1].1.left, nums[0].1.left);
        assert_eq!(nums[1].1.width, nums[0].1.width - 9.0);
    }

    #[test]
    fn indent_on_centered_text_changes_nothing() {
        let vp = Viewport {
            x: 0.0,
            y: 0.0,
            width: 200.0,
            height: 100.0,
        };
        let mut wb = Workbook::default();
        wb.styles.cell_xfs.push(Xf {
            alignment: Some(Alignment {
                h: Some(HAlign::Center),
                ..Alignment::default()
            }),
            ..Xf::default()
        });
        wb.styles.cell_xfs.push(Xf {
            alignment: Some(Alignment {
                h: Some(HAlign::Center),
                indent: Some(2),
                ..Alignment::default()
            }),
            ..Xf::default()
        });
        wb.styles.cell_xfs.push(Xf {
            alignment: Some(Alignment {
                h: Some(HAlign::Fill),
                indent: Some(2),
                ..Alignment::default()
            }),
            ..Xf::default()
        });
        wb.styles.cell_xfs.push(Xf {
            alignment: Some(Alignment {
                h: Some(HAlign::CenterContinuous),
                indent: Some(2),
                ..Alignment::default()
            }),
            ..Xf::default()
        });
        let mut sheet = Sheet::new("Sheet1");
        for row in 0..4u32 {
            sheet.set_cell(
                CellRef::new(row, 0),
                Cell {
                    style: Some(row),
                    ..text_cell("label")
                },
            );
        }
        wb.sheets.push(sheet);

        let dl = build_display_list(&wb, SheetId(0), &vp).unwrap();
        let xs: Vec<f32> = dl
            .commands
            .iter()
            .filter_map(|cmd| match cmd {
                DrawCmd::Text { x, .. } => Some(*x),
                _ => None,
            })
            .collect();
        assert_eq!(xs.len(), 4);
        assert_eq!(xs[1], xs[0]);
        assert_eq!(xs[2], TEXT_PAD_PX);
        assert_eq!(xs[3], xs[0]);
    }

    #[test]
    fn print_mode_indent_scales_with_dpi() {
        let vp = Viewport {
            x: 0.0,
            y: 0.0,
            width: 200.0,
            height: 100.0,
        };
        let mut wb = Workbook::default();
        wb.styles.cell_xfs.push(Xf::default());
        wb.styles.cell_xfs.push(Xf {
            alignment: Some(Alignment {
                h: Some(HAlign::Left),
                indent: Some(2),
                ..Alignment::default()
            }),
            ..Xf::default()
        });
        let mut sheet = Sheet::new("Sheet1");
        sheet.set_cell(CellRef::new(0, 0), text_cell("plain"));
        sheet.set_cell(
            CellRef::new(1, 0),
            Cell {
                style: Some(1),
                ..text_cell("indented")
            },
        );
        wb.sheets.push(sheet);

        let metrics = PrintMetrics {
            dpi: 192.0,
            max_digit_width: 6.0,
            default_row_height_pt: 15.0,
            default_column_width: None,
            font_size_pt: 11.0,
            font_family: "Calibri".into(),
            font_ascent: 10.0,
            font_descent: 3.0,
        };
        let dl = build_frame(
            &wb,
            SheetId(0),
            &vp,
            &[],
            &[],
            |chart| {
                Err::<ChartSpace, _>(RenderError::ChartSourceUnavailable {
                    part: chart.part.clone(),
                })
            },
            Some((&metrics, false)),
        )
        .unwrap();
        let xs: Vec<f32> = dl
            .commands
            .iter()
            .filter_map(|cmd| match cmd {
                DrawCmd::Text { x, .. } => Some(*x),
                _ => None,
            })
            .collect();
        // calibri 11's space is 6.63 device pixels at 192dpi, snapped to 7.
        let scale = 96.0 / metrics.dpi;
        assert_eq!(xs, vec![3.0 * scale, (3.0 + 2.0 * 3.0 * 7.0) * scale]);
    }

    /// x of a plain text cell, a left-indented one, a plain number, a
    /// right-indented number and a left-indented cell in its own font.
    fn indent_xs(
        normal: Option<(&str, f64)>,
        indent: u32,
        print: Option<&PrintMetrics>,
    ) -> Vec<f32> {
        let vp = Viewport {
            x: 0.0,
            y: 0.0,
            width: 400.0,
            height: 200.0,
        };
        let mut wb = Workbook::default();
        wb.styles.fonts = vec![
            normal.map_or_else(Font::default, |(family, size)| Font {
                name: Some(family.into()),
                size_pt: Some(size),
                ..Font::default()
            }),
            Font {
                name: Some("Verdana".into()),
                size_pt: Some(14.0),
                ..Font::default()
            },
        ];
        let aligned = |h, indent, font| Xf {
            font,
            alignment: Some(Alignment {
                h: Some(h),
                indent: Some(indent),
                ..Alignment::default()
            }),
            ..Xf::default()
        };
        wb.styles.cell_xfs = vec![
            Xf::default(),
            aligned(HAlign::Left, indent, None),
            aligned(HAlign::Right, 1, None),
            aligned(HAlign::Left, indent, Some(1)),
        ];
        let mut sheet = Sheet::new("Sheet1");
        let styled = |style, cell: Cell| Cell {
            style: Some(style),
            ..cell
        };
        sheet.set_cell(CellRef::new(0, 0), text_cell("plain"));
        sheet.set_cell(CellRef::new(1, 0), styled(1, text_cell("indented")));
        sheet.set_cell(CellRef::new(2, 0), num_cell(42.0));
        sheet.set_cell(CellRef::new(3, 0), styled(2, num_cell(42.0)));
        sheet.set_cell(CellRef::new(4, 0), styled(3, text_cell("own font")));
        wb.sheets.push(sheet);
        let dl = build_frame(
            &wb,
            SheetId(0),
            &vp,
            &[],
            &[],
            |chart| {
                Err::<ChartSpace, _>(RenderError::ChartSourceUnavailable {
                    part: chart.part.clone(),
                })
            },
            print.map(|metrics| (metrics, false)),
        )
        .unwrap();
        dl.commands
            .iter()
            .filter_map(|cmd| match cmd {
                DrawCmd::Text { x, .. } => Some(*x),
                _ => None,
            })
            .collect()
    }

    fn print_metrics_72(family: &str, size: f32) -> PrintMetrics {
        PrintMetrics {
            dpi: 72.0,
            max_digit_width: 6.0,
            default_row_height_pt: 15.0,
            default_column_width: None,
            font_size_pt: size,
            font_family: family.into(),
            font_ascent: 10.0,
            font_descent: 3.0,
        }
    }

    fn assert_px(actual: f32, expected: f32) {
        assert!((actual - expected).abs() < 1e-3, "{actual} != {expected}");
    }

    /// excel for mac's 72dpi print of the public corpus: a calibri 11
    /// workbook indents 6pt (8px) a level, an arial 10 one 9pt (12px), on
    /// either side and whatever font the cell itself uses.
    #[test]
    fn print_indent_is_three_normal_font_spaces_like_excel() {
        let calibri = print_metrics_72("Calibri", 11.0);
        let xs = indent_xs(Some(("Calibri", 11.0)), 2, Some(&calibri));
        assert_eq!(xs.len(), 5);
        assert_px(xs[1] - xs[0], 16.0);
        assert_px(xs[2] - xs[3], 8.0);
        assert_px(xs[4], xs[1]);

        let arial = print_metrics_72("Arial", 10.0);
        let xs = indent_xs(Some(("Arial", 10.0)), 5, Some(&arial));
        assert_px(xs[1] - xs[0], 60.0);
        assert_px(xs[2] - xs[3], 12.0);
        assert_px(xs[4], xs[1]);
    }

    #[test]
    fn screen_indent_follows_the_normal_font() {
        let xs = indent_xs(None, 1, None);
        assert_eq!(xs.len(), 5);
        assert_px(xs[1] - xs[0], 9.0);
        assert_px(xs[2] - xs[3], 9.0);
        assert_px(xs[4], xs[1]);
        let xs = indent_xs(Some(("Arial", 10.0)), 1, None);
        assert_px(xs[1] - xs[0], 12.0);
        assert_px(xs[2] - xs[3], 12.0);
        let xs = indent_xs(Some(("Courier New", 11.0)), 1, None);
        assert_px(xs[1] - xs[0], 27.0);
    }

    #[test]
    fn the_geometry_builder_without_formats_paints_no_conditional_format() {
        let mut wb = Workbook::default();
        let mut sheet = Sheet::new("Sheet1");
        sheet.set_cell(CellRef::new(0, 0), num_cell(5.0));
        wb.sheets.push(sheet);
        let geometry = GridGeometry::new(&wb.sheets[0], &wb.styles);
        let viewport = Viewport {
            x: 0.0,
            y: 0.0,
            width: 200.0,
            height: 100.0,
        };
        let resolver = |chart: &SheetChart| {
            Err::<ChartSpace, _>(RenderError::ChartSourceUnavailable {
                part: chart.part.clone(),
            })
        };
        let red = |list: &DisplayList| {
            list.commands
                .iter()
                .any(|command| {
                    matches!(command, DrawCmd::FillRect { color, .. } if &**color == "#ff0000")
                })
        };
        let plain = build_display_list_with_geometry(
            &wb,
            SheetId(0),
            &viewport,
            &[],
            &geometry,
            None,
            &[],
            resolver,
        )
        .unwrap();
        let format = Arc::new(DifferentialFormat {
            fill: Some("#ff0000".into()),
            ..DifferentialFormat::default()
        });
        let formatted = build_display_list_with_geometry_and_formats(
            &wb,
            SheetId(0),
            &viewport,
            &[],
            &geometry,
            None,
            &[],
            None,
            resolver,
            |_, _| CellFormats::from([((0, 0), format)]),
        )
        .unwrap();
        assert!(!red(&plain));
        assert!(red(&formatted));
    }
}
