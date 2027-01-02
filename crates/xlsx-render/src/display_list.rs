//! target-agnostic display list consumed by the canvas and raster backends.
//! coordinates are viewport-local pixels; colors are `#rrggbb` strings.

use ooxml_drawingml::GeometryPathCommand;
use serde::{Deserialize, Serialize};
use std::ops::Range;
use std::sync::Arc;
use xlsx_model::{PatternType, RunUnderline};

/// horizontal text anchoring within a cell's clip rect.
#[derive(Debug, Clone, Copy, PartialEq, Eq, Serialize, Deserialize)]
#[serde(rename_all = "camelCase")]
pub enum Align {
    Left,
    Center,
    Right,
}

#[derive(Debug, Clone, Copy, PartialEq, Eq, Serialize, Deserialize)]
#[serde(rename_all = "camelCase")]
pub enum TextValign {
    Top,
    Center,
    Bottom,
}

/// The direction a cell sets for the lines of its text.
#[derive(Debug, Clone, Copy, PartialEq, Eq, Serialize, Deserialize)]
#[serde(rename_all = "camelCase")]
pub enum ReadingOrder {
    Ltr,
    Rtl,
}

/// wrapped cell text: the painter breaks the run into lines no wider than
/// `width` and steps their baselines by `line_height`, the block anchored by
/// `valign` on the single-line baseline `y`. `max_lines` is the most lines the
/// cell keeps, from its whole row or merged area: the painter paints at most
/// that many and aligns them as a block of their own. A list without it paints
/// every line.
#[derive(Debug, Clone, Copy, PartialEq, Serialize, Deserialize)]
#[serde(rename_all = "camelCase")]
pub struct TextWrap {
    pub width: f32,
    pub line_height: f32,
    pub valign: TextValign,
    #[serde(default, skip_serializing_if = "Option::is_none")]
    pub max_lines: Option<u32>,
}

/// Where a run's glyphs sit against the line's baseline.
#[derive(Debug, Clone, Copy, PartialEq, Eq, Serialize, Deserialize)]
#[serde(rename_all = "camelCase")]
pub enum TextRunBaseline {
    Superscript,
    Subscript,
}

/// A span of a text command's text in a font of its own. `start` and `end`
/// count UTF-16 code units, half-open; the runs of a command are sorted and do
/// not overlap. A property left out takes the command's own, and text no run
/// covers paints in the command's font. `font_size` is in points, `color` a
/// resolved `#rrggbb`.
#[derive(Debug, Clone, Default, PartialEq, Serialize, Deserialize)]
#[serde(rename_all = "camelCase")]
pub struct TextRun {
    pub start: u32,
    pub end: u32,
    #[serde(default, skip_serializing_if = "Option::is_none")]
    pub font_family: Option<Arc<str>>,
    #[serde(default, skip_serializing_if = "Option::is_none")]
    pub font_size: Option<f32>,
    #[serde(default, skip_serializing_if = "Option::is_none")]
    pub bold: Option<bool>,
    #[serde(default, skip_serializing_if = "Option::is_none")]
    pub italic: Option<bool>,
    #[serde(default, skip_serializing_if = "Option::is_none")]
    pub underline: Option<bool>,
    #[serde(default, skip_serializing_if = "Option::is_none")]
    pub underline_style: Option<RunUnderline>,
    #[serde(default, skip_serializing_if = "Option::is_none")]
    pub strike: Option<bool>,
    #[serde(default, skip_serializing_if = "Option::is_none")]
    pub color: Option<Arc<str>>,
    #[serde(default, skip_serializing_if = "Option::is_none")]
    pub baseline: Option<TextRunBaseline>,
    /// The level of the run's writing direction (UAX #9), odd from right to left. Set on every run
    /// of a text with a right-to-left character, and then the runs cover all of it.
    #[serde(default, skip_serializing_if = "Option::is_none")]
    pub bidi_level: Option<u8>,
}

impl TextRun {
    /// The run as byte offsets into `text`. An offset inside a character, such
    /// as between the halves of a surrogate pair, moves back to that
    /// character's start; offsets past the end clamp to it.
    pub fn byte_range(&self, text: &str) -> Range<usize> {
        let start = utf16_to_byte(text, self.start);
        start..utf16_to_byte(text, self.end).max(start)
    }
}

fn utf16_to_byte(text: &str, offset: u32) -> usize {
    let offset = offset as usize;
    let mut units = 0;
    for (byte, ch) in text.char_indices() {
        units += ch.len_utf16();
        if units > offset {
            return byte;
        }
    }
    text.len()
}

/// a rectangle in viewport-local pixels.
#[derive(Debug, Clone, Copy, Default, PartialEq, Serialize, Deserialize)]
pub struct Rect {
    pub x: f32,
    pub y: f32,
    pub w: f32,
    pub h: f32,
}

/// fractions of a picture's source discarded from each edge by `a:srcRect`.
#[derive(Debug, Clone, Copy, Default, PartialEq, Serialize, Deserialize)]
pub struct ImageCrop {
    #[serde(default, skip_serializing_if = "is_zero")]
    pub left: f32,
    #[serde(default, skip_serializing_if = "is_zero")]
    pub top: f32,
    #[serde(default, skip_serializing_if = "is_zero")]
    pub right: f32,
    #[serde(default, skip_serializing_if = "is_zero")]
    pub bottom: f32,
}

impl ImageCrop {
    pub fn is_whole(&self) -> bool {
        *self == Self::default()
    }
}

/// a picture mirrored, then turned clockwise by `rotation_deg`, about the middle of its rect.
#[derive(Debug, Clone, Copy, Default, PartialEq, Serialize, Deserialize)]
#[serde(rename_all = "camelCase")]
pub struct ImageTurn {
    #[serde(default, skip_serializing_if = "is_zero")]
    pub rotation_deg: f32,
    #[serde(default, skip_serializing_if = "is_false")]
    pub flip_h: bool,
    #[serde(default, skip_serializing_if = "is_false")]
    pub flip_v: bool,
}

impl ImageTurn {
    pub fn is_none(&self) -> bool {
        *self == Self::default()
    }

    /// `[a, b, c, d]` of `x' = a x + c y`, `y' = b x + d y`, exact for quarter turns.
    pub fn matrix(&self) -> [f32; 4] {
        let degrees = self.rotation_deg.rem_euclid(360.0);
        let (sin, cos) = if degrees == 90.0 {
            (1.0, 0.0)
        } else if degrees == 180.0 {
            (0.0, -1.0)
        } else if degrees == 270.0 {
            (-1.0, 0.0)
        } else {
            degrees.to_radians().sin_cos()
        };
        let side = |flip| if flip { -1.0 } else { 1.0 };
        let (x, y) = (side(self.flip_h), side(self.flip_v));
        [cos * x, sin * x, -sin * y, cos * y]
    }

    /// The upright box around a picture of `rect` once it is turned.
    pub fn bounds(&self, rect: Rect) -> Rect {
        let [a, b, c, d] = self.matrix().map(f32::abs);
        let (w, h) = (a * rect.w + c * rect.h, b * rect.w + d * rect.h);
        Rect {
            x: rect.x + (rect.w - w) / 2.0,
            y: rect.y + (rect.h - h) / 2.0,
            w,
            h,
        }
    }
}

/// a single primitive. `op` tags the variant with a stable string discriminant;
/// style fields skip-serialize at their defaults for backward compatibility.
#[derive(Debug, Clone, PartialEq, Serialize, Deserialize)]
#[serde(tag = "op", rename_all = "camelCase", rename_all_fields = "camelCase")]
pub enum DrawCmd {
    PatternFill {
        x: f32,
        y: f32,
        w: f32,
        h: f32,
        pattern: PatternType,
        fg: Arc<str>,
        bg: Arc<str>,
        origin_x: f32,
        origin_y: f32,
        #[serde(default, skip_serializing_if = "Option::is_none")]
        clip: Option<Rect>,
    },
    FillRect {
        x: f32,
        y: f32,
        w: f32,
        h: f32,
        color: Arc<str>,
        #[serde(default, skip_serializing_if = "Option::is_none")]
        clip: Option<Rect>,
    },
    Line {
        x1: f32,
        y1: f32,
        x2: f32,
        y2: f32,
        width: f32,
        color: Arc<str>,
        /// `None` = solid; `"dashed"`/`"dotted"`/`"double"` request a backend stroke pattern.
        #[serde(default, skip_serializing_if = "Option::is_none")]
        style: Option<Arc<str>>,
        /// Rail width of a `"double"` line: two rails this wide on the outer edges of
        /// `width`. Without it, painters keep the legacy rails derived from `width`.
        #[serde(default, skip_serializing_if = "Option::is_none")]
        rail: Option<f32>,
        #[serde(default, skip_serializing_if = "Option::is_none")]
        clip: Option<Rect>,
    },
    Path {
        commands: Vec<GeometryPathCommand>,
        fill: Arc<str>,
        #[serde(default, skip_serializing_if = "Option::is_none")]
        stroke: Option<PathStroke>,
        #[serde(default, skip_serializing_if = "Option::is_none")]
        clip: Option<Rect>,
    },
    #[serde(rename_all = "camelCase")]
    Text {
        x: f32,
        y: f32,
        text: Arc<str>,
        font_size: f32,
        /// resolved font color, `#rrggbb` (a number-format `[Red]` prefix already applied).
        color: Arc<str>,
        clip: Rect,
        align: Align,
        #[serde(default, skip_serializing_if = "is_false")]
        bold: bool,
        #[serde(default, skip_serializing_if = "is_false")]
        italic: bool,
        #[serde(default, skip_serializing_if = "is_false")]
        underline: bool,
        /// The kind of `underline` when it is not single.
        #[serde(default, skip_serializing_if = "Option::is_none")]
        underline_style: Option<RunUnderline>,
        #[serde(default, skip_serializing_if = "is_false")]
        strike: bool,
        #[serde(default, skip_serializing_if = "Option::is_none")]
        highlight: Option<Arc<str>>,
        #[serde(default, skip_serializing_if = "is_false")]
        dashed_underline: bool,
        /// font family from the style font; the backend falls back to its default face.
        #[serde(default, skip_serializing_if = "Option::is_none")]
        font_family: Option<Arc<str>>,
        #[serde(default, skip_serializing_if = "Option::is_none")]
        number_format: Option<crate::NumberFormatLayout>,
        /// preview text that is not the cell's committed value (a ghost `new`);
        /// excluded from a11y text recovery.
        #[serde(default, skip_serializing_if = "is_false")]
        ghost: bool,
        #[serde(default, skip_serializing_if = "is_false")]
        chart: bool,
        #[serde(default, skip_serializing_if = "Option::is_none")]
        rotation_deg: Option<f32>,
        #[serde(default, skip_serializing_if = "Option::is_none")]
        rotation_box: Option<Rect>,
        #[serde(default, skip_serializing_if = "Option::is_none")]
        rotation_valign: Option<TextValign>,
        #[serde(default, skip_serializing_if = "is_false")]
        stacked: bool,
        /// whether each line of the text runs from right to left.
        #[serde(default, skip_serializing_if = "is_false")]
        rtl: bool,
        /// the reading order the cell sets; absent when its text decides.
        #[serde(default, skip_serializing_if = "Option::is_none")]
        reading_order: Option<ReadingOrder>,
        /// whether the cell sets the side its text stands at; otherwise its value decides.
        #[serde(default, skip_serializing_if = "is_false")]
        explicit_align: bool,
        #[serde(default, skip_serializing_if = "Option::is_none")]
        wrap: Option<TextWrap>,
        /// spans of `text` in fonts of their own; empty when the cell has no
        /// source runs, does not paint its stored text as it is, or its row
        /// has no room for the runs' layout.
        #[serde(default, skip_serializing_if = "Vec::is_empty")]
        runs: Vec<TextRun>,
    },
    /// a picture: the image part `asset_id` names, its `crop` discarded and the
    /// rest stretched over the rect, then turned. The host supplies the encoded
    /// bytes.
    Image {
        x: f32,
        y: f32,
        w: f32,
        h: f32,
        asset_id: Arc<str>,
        #[serde(default, skip_serializing_if = "ImageCrop::is_whole")]
        crop: ImageCrop,
        #[serde(default, skip_serializing_if = "ImageTurn::is_none")]
        turn: ImageTurn,
        #[serde(default, skip_serializing_if = "Option::is_none")]
        clip: Option<Rect>,
    },
}

fn is_false(b: &bool) -> bool {
    !*b
}

fn is_zero(value: &f32) -> bool {
    *value == 0.0
}

#[derive(Debug, Clone, PartialEq, Serialize, Deserialize)]
pub struct PathStroke {
    pub color: Arc<str>,
    pub width: f32,
}

/// viewport-local grid boundaries for overlay hit-testing. offset vecs are
/// `visible count + 1` long; `offsets[i+1] - offsets[i]` is cell `i`'s span.
#[derive(Debug, Clone, PartialEq, Default, Serialize, Deserialize)]
#[serde(rename_all = "camelCase")]
pub struct GridMeta {
    pub start_row: u32,
    pub start_col: u32,
    /// Leading tracks pinned by the frozen pane; absent when nothing is frozen.
    #[serde(default, skip_serializing_if = "Option::is_none")]
    pub frozen_rows: Option<u32>,
    #[serde(default, skip_serializing_if = "Option::is_none")]
    pub frozen_cols: Option<u32>,
    /// Viewport-pixel position of the freeze line on each axis; absent when the
    /// frozen extent does not split the viewport (or nothing is frozen).
    #[serde(default, skip_serializing_if = "Option::is_none")]
    pub divider_x: Option<f32>,
    #[serde(default, skip_serializing_if = "Option::is_none")]
    pub divider_y: Option<f32>,
    #[serde(default, skip_serializing_if = "Option::is_none")]
    pub row_indices: Option<Vec<u32>>,
    #[serde(default, skip_serializing_if = "Option::is_none")]
    pub col_indices: Option<Vec<u32>>,
    #[serde(default, skip_serializing_if = "Vec::is_empty")]
    pub hidden_row_spans: Vec<(u32, u32)>,
    #[serde(default, skip_serializing_if = "Vec::is_empty")]
    pub hidden_col_spans: Vec<(u32, u32)>,
    pub row_offsets: Vec<f32>,
    pub col_offsets: Vec<f32>,
    /// full track sizes parallel to `row_offsets`/`col_offsets`: the sheet-px
    /// extent of each visible track, even when a frozen pane clips its start.
    #[serde(default, skip_serializing_if = "Vec::is_empty")]
    pub row_sizes: Vec<f32>,
    #[serde(default, skip_serializing_if = "Vec::is_empty")]
    pub col_sizes: Vec<f32>,
}

#[derive(Debug, Clone, PartialEq, Eq, Serialize, Deserialize)]
#[serde(rename_all = "camelCase")]
pub struct HyperlinkRegion {
    pub top: u32,
    pub left: u32,
    pub bottom: u32,
    pub right: u32,
    #[serde(default, skip_serializing_if = "Option::is_none")]
    pub external_target: Option<String>,
    #[serde(default, skip_serializing_if = "Option::is_none")]
    pub location: Option<String>,
    #[serde(default, skip_serializing_if = "Option::is_none")]
    pub tooltip: Option<String>,
}

/// a chart's placement in the frame: the id that addresses it across the wasm
/// boundary, what a screen reader reads, whether the renderer managed to draw
/// it, its full viewport-local rect and the visible part after pane clipping.
/// A chart that degraded to a placeholder still gets a region, so it stays an
/// addressable object on the sheet.
#[derive(Debug, Clone, PartialEq, Serialize, Deserialize)]
#[serde(rename_all = "camelCase")]
pub struct ChartRegion {
    /// `SheetChart::frame_id` — the drawing part and the anchor in it, unique
    /// within a sheet. Not the chart part, which two anchors may share.
    pub id: String,
    pub label: String,
    /// the chart could not be drawn; a neutral box occupies its rect instead.
    #[serde(default, skip_serializing_if = "is_false")]
    pub placeholder: bool,
    pub rect: Rect,
    /// `rect` intersected with the pane band it paints in — the hit area.
    pub clip: Rect,
    /// whether the anchor can be repinned; an absolute one cannot.
    pub movable: bool,
    /// whether the anchor can be resized. A two-cell anchor writes both
    /// corners back, so it can; a one-cell extent never is.
    pub resizable: bool,
    /// Where the chart lies among the frame's charts and pictures, the topmost
    /// highest; only in a frame with [`PictureRegion`]s.
    #[serde(default, skip_serializing_if = "Option::is_none")]
    pub order: Option<u32>,
}

/// An image on the sheet that an edit can name, placed like a [`ChartRegion`].
#[derive(Debug, Clone, PartialEq, Serialize, Deserialize)]
#[serde(rename_all = "camelCase")]
pub struct PictureRegion {
    pub id: String,
    /// The alternative text, empty when there is none.
    pub label: String,
    pub rect: Rect,
    /// `rect` intersected with the pane band it paints in: the hit area.
    pub clip: Rect,
    pub movable: bool,
    pub resizable: bool,
    /// The corners of a turned picture in order around it, where they are not those of `rect`, which
    /// then lies around them.
    #[serde(default, skip_serializing_if = "Option::is_none")]
    pub corners: Option<[[f32; 2]; 4]>,
    #[serde(default, skip_serializing_if = "Option::is_none")]
    pub order: Option<u32>,
}

/// former name of [`ChartRegion`], when it carried the label alone.
pub type ChartA11yAttrs = ChartRegion;

/// a full frame for one viewport, sized in pixels; commands are emitted in a
/// fixed order so serialized output is deterministic.
#[derive(Debug, Clone, PartialEq, Serialize, Deserialize)]
pub struct DisplayList {
    pub width: f32,
    pub height: f32,
    pub commands: Vec<DrawCmd>,
    pub grid: GridMeta,
    #[serde(default, skip_serializing_if = "Vec::is_empty")]
    pub hyperlinks: Vec<HyperlinkRegion>,
    #[serde(default, skip_serializing_if = "Vec::is_empty")]
    pub charts: Vec<ChartRegion>,
    #[serde(default, skip_serializing_if = "Vec::is_empty")]
    pub pictures: Vec<PictureRegion>,
    #[serde(default, skip_serializing_if = "is_false")]
    pub truncated: bool,
}

/// scale every coordinate, size, stroke width, and font size by `factor`,
/// leaving colors and text alone — the entire 2x/hidpi story.
pub fn scaled(dl: DisplayList, factor: f32) -> DisplayList {
    let commands = dl
        .commands
        .into_iter()
        .map(|c| match c {
            DrawCmd::PatternFill {
                x,
                y,
                w,
                h,
                pattern,
                fg,
                bg,
                origin_x,
                origin_y,
                clip,
            } => DrawCmd::PatternFill {
                x: x * factor,
                y: y * factor,
                w: w * factor,
                h: h * factor,
                pattern,
                fg,
                bg,
                origin_x: origin_x * factor,
                origin_y: origin_y * factor,
                clip: clip.map(|clip| scale_rect(clip, factor)),
            },
            DrawCmd::FillRect {
                x,
                y,
                w,
                h,
                color,
                clip,
            } => DrawCmd::FillRect {
                x: x * factor,
                y: y * factor,
                w: w * factor,
                h: h * factor,
                color,
                clip: clip.map(|clip| scale_rect(clip, factor)),
            },
            DrawCmd::Line {
                x1,
                y1,
                x2,
                y2,
                width,
                color,
                style,
                rail,
                clip,
            } => DrawCmd::Line {
                x1: x1 * factor,
                y1: y1 * factor,
                x2: x2 * factor,
                y2: y2 * factor,
                width: width * factor,
                color,
                style,
                rail: rail.map(|rail| rail * factor),
                clip: clip.map(|clip| scale_rect(clip, factor)),
            },
            DrawCmd::Path {
                commands,
                fill,
                stroke,
                clip,
            } => DrawCmd::Path {
                commands: commands
                    .into_iter()
                    .map(|command| scale_path_command(command, factor))
                    .collect(),
                fill,
                stroke: stroke.map(|stroke| PathStroke {
                    color: stroke.color,
                    width: stroke.width * factor,
                }),
                clip: clip.map(|clip| scale_rect(clip, factor)),
            },
            DrawCmd::Text {
                x,
                y,
                text,
                font_size,
                color,
                clip,
                align,
                bold,
                italic,
                underline,
                underline_style,
                strike,
                highlight,
                dashed_underline,
                font_family,
                number_format,
                ghost,
                chart,
                rotation_deg,
                rotation_box,
                rotation_valign,
                stacked,
                rtl,
                reading_order,
                explicit_align,
                wrap,
                runs,
            } => DrawCmd::Text {
                x: x * factor,
                y: y * factor,
                text,
                font_size: font_size * factor,
                color,
                clip: scale_rect(clip, factor),
                align,
                bold,
                italic,
                underline,
                underline_style,
                strike,
                highlight,
                dashed_underline,
                font_family,
                number_format: number_format.map(|mut layout| {
                    layout.left *= factor;
                    layout.width *= factor;
                    layout
                }),
                ghost,
                chart,
                rotation_deg,
                rotation_box: rotation_box.map(|rect| scale_rect(rect, factor)),
                rotation_valign,
                stacked,
                rtl,
                reading_order,
                explicit_align,
                wrap: wrap.map(|wrap| TextWrap {
                    width: wrap.width * factor,
                    line_height: wrap.line_height * factor,
                    valign: wrap.valign,
                    max_lines: wrap.max_lines,
                }),
                runs: runs
                    .into_iter()
                    .map(|run| TextRun {
                        font_size: run.font_size.map(|size| size * factor),
                        ..run
                    })
                    .collect(),
            },
            DrawCmd::Image {
                x,
                y,
                w,
                h,
                asset_id,
                crop,
                turn,
                clip,
            } => DrawCmd::Image {
                x: x * factor,
                y: y * factor,
                w: w * factor,
                h: h * factor,
                asset_id,
                crop,
                turn,
                clip: clip.map(|clip| scale_rect(clip, factor)),
            },
        })
        .collect();

    DisplayList {
        truncated: dl.truncated,
        width: dl.width * factor,
        height: dl.height * factor,
        commands,
        grid: GridMeta {
            start_row: dl.grid.start_row,
            start_col: dl.grid.start_col,
            frozen_rows: dl.grid.frozen_rows,
            frozen_cols: dl.grid.frozen_cols,
            divider_x: dl.grid.divider_x.map(|x| x * factor),
            divider_y: dl.grid.divider_y.map(|y| y * factor),
            hidden_row_spans: dl.grid.hidden_row_spans,
            hidden_col_spans: dl.grid.hidden_col_spans,
            row_indices: dl.grid.row_indices,
            col_indices: dl.grid.col_indices,
            row_offsets: dl
                .grid
                .row_offsets
                .into_iter()
                .map(|v| v * factor)
                .collect(),
            col_offsets: dl
                .grid
                .col_offsets
                .into_iter()
                .map(|v| v * factor)
                .collect(),
            row_sizes: dl.grid.row_sizes.into_iter().map(|v| v * factor).collect(),
            col_sizes: dl.grid.col_sizes.into_iter().map(|v| v * factor).collect(),
        },
        hyperlinks: dl.hyperlinks,
        charts: dl
            .charts
            .into_iter()
            .map(|chart| ChartRegion {
                id: chart.id,
                label: chart.label,
                placeholder: chart.placeholder,
                rect: scale_rect(chart.rect, factor),
                clip: scale_rect(chart.clip, factor),
                movable: chart.movable,
                resizable: chart.resizable,
                order: chart.order,
            })
            .collect(),
        pictures: dl
            .pictures
            .into_iter()
            .map(|picture| PictureRegion {
                rect: scale_rect(picture.rect, factor),
                clip: scale_rect(picture.clip, factor),
                corners: picture
                    .corners
                    .map(|corners| corners.map(|corner| corner.map(|at| at * factor))),
                ..picture
            })
            .collect(),
    }
}

pub fn border_dash(style: &str) -> &'static [f32] {
    match style {
        "dashed" => &[4.0, 2.0],
        "dotted" => &[1.0, 2.0],
        "mediumDashed" => &[8.0, 4.0],
        "dashDot" | "slantDashDot" => &[4.0, 2.0, 1.0, 2.0],
        "mediumDashDot" => &[8.0, 4.0, 2.0, 4.0],
        "dashDotDot" => &[4.0, 2.0, 1.0, 2.0, 1.0, 2.0],
        "mediumDashDotDot" => &[8.0, 4.0, 2.0, 4.0, 2.0, 4.0],
        _ => &[],
    }
}

fn scale_rect(rect: Rect, factor: f32) -> Rect {
    Rect {
        x: rect.x * factor,
        y: rect.y * factor,
        w: rect.w * factor,
        h: rect.h * factor,
    }
}

fn scale_path_command(command: GeometryPathCommand, factor: f32) -> GeometryPathCommand {
    let factor = f64::from(factor);
    match command {
        GeometryPathCommand::Move { x, y } => GeometryPathCommand::Move {
            x: x * factor,
            y: y * factor,
        },
        GeometryPathCommand::Line { x, y } => GeometryPathCommand::Line {
            x: x * factor,
            y: y * factor,
        },
        GeometryPathCommand::Quad { cpx, cpy, x, y } => GeometryPathCommand::Quad {
            cpx: cpx * factor,
            cpy: cpy * factor,
            x: x * factor,
            y: y * factor,
        },
        GeometryPathCommand::Cubic {
            cp1x,
            cp1y,
            cp2x,
            cp2y,
            x,
            y,
        } => GeometryPathCommand::Cubic {
            cp1x: cp1x * factor,
            cp1y: cp1y * factor,
            cp2x: cp2x * factor,
            cp2y: cp2y * factor,
            x: x * factor,
            y: y * factor,
        },
        GeometryPathCommand::Close => GeometryPathCommand::Close,
    }
}

#[cfg(test)]
mod tests {
    use super::*;

    fn sample() -> DisplayList {
        DisplayList {
            truncated: false,
            width: 100.0,
            height: 50.0,
            commands: vec![
                DrawCmd::FillRect {
                    x: 1.0,
                    y: 2.0,
                    w: 10.0,
                    h: 20.0,
                    color: "#ffffff".into(),
                    clip: None,
                },
                DrawCmd::Line {
                    x1: 0.0,
                    y1: 4.0,
                    x2: 100.0,
                    y2: 4.0,
                    width: 1.0,
                    color: "#d4d4d4".into(),
                    style: None,
                    rail: None,
                    clip: None,
                },
                DrawCmd::Path {
                    commands: vec![
                        GeometryPathCommand::Move { x: 1.0, y: 2.0 },
                        GeometryPathCommand::Quad {
                            cpx: 3.0,
                            cpy: 4.0,
                            x: 5.0,
                            y: 6.0,
                        },
                    ],
                    fill: "#123456".into(),
                    stroke: Some(PathStroke {
                        color: "#654321".into(),
                        width: 2.0,
                    }),
                    clip: Some(Rect {
                        x: 0.0,
                        y: 0.0,
                        w: 10.0,
                        h: 10.0,
                    }),
                },
                DrawCmd::Text {
                    x: 3.0,
                    y: 8.0,
                    text: "hi".into(),
                    font_size: 11.0,
                    color: "#000000".into(),
                    clip: Rect {
                        x: 2.0,
                        y: 6.0,
                        w: 12.0,
                        h: 16.0,
                    },
                    align: Align::Left,
                    bold: false,
                    italic: false,
                    underline: false,
                    underline_style: None,
                    strike: false,
                    highlight: None,
                    dashed_underline: false,
                    font_family: None,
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
                    wrap: Some(TextWrap {
                        width: 8.0,
                        line_height: 18.0,
                        valign: TextValign::Top,
                        max_lines: Some(2),
                    }),
                    runs: Vec::new(),
                },
                DrawCmd::Image {
                    x: 5.0,
                    y: 6.0,
                    w: 7.0,
                    h: 8.0,
                    asset_id: "xl/media/image1.png".into(),
                    crop: ImageCrop {
                        left: 0.25,
                        ..ImageCrop::default()
                    },
                    turn: ImageTurn {
                        rotation_deg: 30.0,
                        ..ImageTurn::default()
                    },
                    clip: Some(Rect {
                        x: 5.0,
                        y: 6.0,
                        w: 3.0,
                        h: 8.0,
                    }),
                },
            ],
            grid: GridMeta {
                start_row: 1,
                start_col: 2,
                frozen_rows: Some(1),
                frozen_cols: Some(2),
                divider_x: Some(8.0),
                divider_y: Some(4.0),
                hidden_row_spans: vec![(10, 20)],
                hidden_col_spans: vec![(4, 5)],
                row_indices: None,
                col_indices: None,
                row_offsets: vec![0.0, 20.0],
                col_offsets: vec![0.0, 64.0],
                row_sizes: vec![20.0],
                col_sizes: vec![64.0],
            },
            hyperlinks: Vec::new(),
            charts: vec![ChartRegion {
                id: "xl/charts/chart1.xml".into(),
                label: "Revenue chart".into(),
                placeholder: false,
                rect: Rect {
                    x: 10.0,
                    y: 20.0,
                    w: 30.0,
                    h: 40.0,
                },
                clip: Rect {
                    x: 10.0,
                    y: 20.0,
                    w: 15.0,
                    h: 40.0,
                },
                movable: true,
                resizable: true,
                order: None,
            }],
            pictures: Vec::new(),
        }
    }

    #[test]
    fn an_image_without_a_turn_says_nothing_of_one() {
        let image = |turn| DrawCmd::Image {
            x: 1.0,
            y: 2.0,
            w: 3.0,
            h: 4.0,
            asset_id: "a".into(),
            crop: ImageCrop::default(),
            turn,
            clip: None,
        };
        let plain = serde_json::to_string(&image(ImageTurn::default())).unwrap();
        assert_eq!(
            plain,
            r#"{"op":"image","x":1.0,"y":2.0,"w":3.0,"h":4.0,"assetId":"a"}"#
        );
        let turned = image(ImageTurn {
            rotation_deg: 90.0,
            flip_h: true,
            flip_v: false,
        });
        let json = serde_json::to_string(&turned).unwrap();
        assert!(
            json.contains(r#""turn":{"rotationDeg":90.0,"flipH":true}"#),
            "{json}"
        );
        assert_eq!(serde_json::from_str::<DrawCmd>(&json).unwrap(), turned);
    }

    #[test]
    fn json_round_trip_restores_omitted_defaults() {
        let list = sample();
        let json = serde_json::to_string(&list).unwrap();
        assert_eq!(serde_json::from_str::<DisplayList>(&json).unwrap(), list);
    }

    #[test]
    fn scaled_multiplies_every_geometry_field() {
        let dl = scaled(sample(), 2.0);
        assert_eq!(dl.width, 200.0);
        assert_eq!(dl.height, 100.0);
        match &dl.commands[0] {
            DrawCmd::FillRect {
                x, y, w, h, color, ..
            } => {
                assert_eq!((*x, *y, *w, *h), (2.0, 4.0, 20.0, 40.0));
                assert_eq!(&**color, "#ffffff");
            }
            _ => panic!("expected fill rect"),
        }
        match &dl.commands[1] {
            DrawCmd::Line { x2, y2, width, .. } => {
                assert_eq!((*x2, *y2, *width), (200.0, 8.0, 2.0));
            }
            _ => panic!("expected line"),
        }
        match &dl.commands[2] {
            DrawCmd::Path {
                commands,
                stroke,
                clip,
                ..
            } => {
                assert!(matches!(
                    commands.get(1),
                    Some(GeometryPathCommand::Quad {
                        cpx,
                        cpy,
                        x,
                        y
                    }) if (*cpx, *cpy, *x, *y) == (6.0, 8.0, 10.0, 12.0)
                ));
                assert_eq!(stroke.as_ref().map(|stroke| stroke.width), Some(4.0));
                assert_eq!(clip.as_ref().map(|clip| clip.w), Some(20.0));
            }
            _ => panic!("expected path"),
        }
        match &dl.commands[3] {
            DrawCmd::Text {
                x,
                font_size,
                clip,
                text,
                wrap,
                ..
            } => {
                assert_eq!(
                    *wrap,
                    Some(TextWrap {
                        width: 16.0,
                        line_height: 36.0,
                        valign: TextValign::Top,
                        max_lines: Some(2),
                    })
                );
                assert_eq!(*x, 6.0);
                assert_eq!(*font_size, 22.0);
                assert_eq!((clip.x, clip.w), (4.0, 24.0));
                assert_eq!(&**text, "hi");
            }
            _ => panic!("expected text"),
        }
        match &dl.commands[4] {
            DrawCmd::Image {
                x,
                w,
                crop,
                turn,
                clip,
                ..
            } => {
                assert_eq!((*x, *w, crop.left), (10.0, 14.0, 0.25));
                assert_eq!(turn.rotation_deg, 30.0);
                assert_eq!(clip.map(|clip| clip.w), Some(6.0));
            }
            _ => panic!("expected image"),
        }
        assert_eq!(dl.grid.start_row, 1);
        assert_eq!(dl.grid.frozen_rows, Some(1));
        assert_eq!(dl.grid.frozen_cols, Some(2));
        assert_eq!(dl.grid.divider_x, Some(16.0));
        assert_eq!(dl.grid.divider_y, Some(8.0));
        assert_eq!(dl.grid.hidden_row_spans, vec![(10, 20)]);
        assert_eq!(dl.grid.hidden_col_spans, vec![(4, 5)]);
        assert_eq!(dl.grid.col_offsets, vec![0.0, 128.0]);
        assert_eq!(dl.charts[0].label, "Revenue chart");
        assert_eq!(dl.charts[0].id, "xl/charts/chart1.xml");
        assert_eq!(
            dl.charts[0].rect,
            Rect {
                x: 20.0,
                y: 40.0,
                w: 60.0,
                h: 80.0
            }
        );
        assert_eq!(dl.charts[0].clip.w, 30.0);
    }

    #[test]
    fn scaled_by_one_is_identity() {
        let dl = sample();
        assert_eq!(scaled(dl.clone(), 1.0), dl);
    }

    fn styled_text(runs: Vec<TextRun>) -> DrawCmd {
        DrawCmd::Text {
            x: 3.0,
            y: 8.0,
            text: "hi".into(),
            font_size: 11.0,
            color: "#000000".into(),
            clip: Rect {
                x: 2.0,
                y: 6.0,
                w: 12.0,
                h: 16.0,
            },
            align: Align::Left,
            bold: true,
            italic: false,
            underline: true,
            underline_style: Some(RunUnderline::Double),
            strike: false,
            highlight: None,
            dashed_underline: false,
            font_family: Some("Calibri".into()),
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
            wrap: Some(TextWrap {
                width: 8.0,
                line_height: 18.0,
                valign: TextValign::Top,
                max_lines: Some(2),
            }),
            runs,
        }
    }

    const STYLED_TEXT_JSON: &str = concat!(
        r##"{"op":"text","x":3.0,"y":8.0,"text":"hi","fontSize":11.0,"color":"#000000","##,
        r#""clip":{"x":2.0,"y":6.0,"w":12.0,"h":16.0},"align":"left","bold":true,"#,
        r#""underline":true,"underlineStyle":"double","fontFamily":"Calibri","#,
        r#""wrap":{"width":8.0,"lineHeight":18.0,"valign":"top","maxLines":2}}"#,
    );

    fn two_runs() -> Vec<TextRun> {
        vec![
            TextRun {
                start: 0,
                end: 1,
                bold: Some(true),
                color: Some("#ff0000".into()),
                ..TextRun::default()
            },
            TextRun {
                start: 1,
                end: 2,
                font_family: Some("Cambria".into()),
                font_size: Some(14.0),
                italic: Some(false),
                underline: Some(true),
                underline_style: Some(RunUnderline::Double),
                strike: Some(true),
                baseline: Some(TextRunBaseline::Superscript),
                ..TextRun::default()
            },
        ]
    }

    #[test]
    fn text_without_runs_serializes_as_before() {
        let json = serde_json::to_string(&styled_text(Vec::new())).unwrap();
        assert_eq!(json, STYLED_TEXT_JSON);
        assert_eq!(
            serde_json::from_str::<DrawCmd>(STYLED_TEXT_JSON).unwrap(),
            styled_text(Vec::new())
        );
    }

    #[test]
    fn text_runs_serialize_last_in_camel_case_without_unset_properties() {
        let json = serde_json::to_string(&styled_text(two_runs())).unwrap();
        let runs = concat!(
            r##","runs":[{"start":0,"end":1,"bold":true,"color":"#ff0000"},"##,
            r#"{"start":1,"end":2,"fontFamily":"Cambria","fontSize":14.0,"italic":false,"#,
            r#""underline":true,"underlineStyle":"double","strike":true,"#,
            r#""baseline":"superscript"}]}"#,
        );
        let expected = format!("{}{runs}", STYLED_TEXT_JSON.strip_suffix('}').unwrap());
        assert_eq!(json, expected);
        assert_eq!(
            serde_json::from_str::<DrawCmd>(&json).unwrap(),
            styled_text(two_runs())
        );
    }

    #[test]
    fn scaled_scales_run_font_sizes() {
        let dl = DisplayList {
            commands: vec![styled_text(two_runs())],
            ..sample()
        };
        let DrawCmd::Text {
            font_size, runs, ..
        } = &scaled(dl, 2.0).commands[0]
        else {
            panic!("expected text");
        };
        assert_eq!(*font_size, 22.0);
        assert_eq!(
            runs.iter().map(|run| run.font_size).collect::<Vec<_>>(),
            vec![None, Some(28.0)]
        );
        assert_eq!(runs[1].start, 1);
        assert_eq!(runs[1].end, 2);
    }

    fn span(start: u32, end: u32) -> TextRun {
        TextRun {
            start,
            end,
            ..TextRun::default()
        }
    }

    #[test]
    fn run_byte_range_converts_utf16_offsets() {
        let text = "A中😀B";
        let range = |start, end| span(start, end).byte_range(text);
        assert_eq!(range(0, 1), 0..1);
        assert_eq!(range(1, 2), 1..4);
        assert_eq!(range(2, 4), 4..8);
        assert_eq!(range(4, 5), 8..9);
        assert_eq!(range(1, 3), 1..4);
        assert_eq!(range(3, 5), 4..9);
        assert_eq!(range(0, 99), 0..9);
        assert_eq!(range(7, 99), 9..9);
        assert_eq!(range(4, 2), 8..8);
    }
}
