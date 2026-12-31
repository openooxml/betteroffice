//! The shapes of a chart's `c:userShapes` part, laid over the finished chart.

use super::{
    EMU_PER_PIXEL, Emitter, LABEL_TEXT_SLACK, MAX_LABEL_CHARS, MAX_PLOT_COORD, MAX_PLOT_OPS,
    PlotFont, PlotOp, PlotRect, PlotSink, PlotStroke, PlotTextAlign, PlotTextStyle, ResolvedText,
    TITLE_ASCENT_EM, TITLE_LINE_EM, TextAnchor, fallback_font_width, hex, line_width,
    measured_text_width, plot_fill_color, plot_fill_from_model, plot_text_from_model,
    push_text_aligned,
};
use crate::GeometryPathCommand;
use crate::chart::model::{
    ChartShapeText, ChartUserShape, ChartUserShapeAnchor, ShapeFormula, ShapeFormulaItem,
};
use crate::fmath;
use crate::geometry::{
    PresetGeometryPath, PresetPathFill, connector_geometry_for_rendering,
    preset_geometry_default_adjustments, preset_geometry_layers, preset_geometry_to_path,
};

/// Excel's text box text where nothing sets it: 11 pt black.
const SHAPE_TEXT_PX: f64 = 11.0 * 4.0 / 3.0;
const SHAPE_TEXT_COLOR: &str = "000000";
/// Paints a path that only strokes.
const NO_FILL: &str = "#FFFFFF00";

/// Draw ops for shapes of their own, outside any chart, over `rect`.
pub fn plot_shapes_into<S: PlotSink + ?Sized>(
    shapes: &[ChartUserShape],
    rect: PlotRect,
    sink: &mut S,
) {
    let ops = &mut Emitter {
        sink,
        remaining: MAX_PLOT_OPS,
        estimated_text: false,
    };
    emit_user_shapes(ops, shapes, rect);
}

pub(super) fn emit_user_shapes<S: PlotSink + ?Sized>(
    ops: &mut Emitter<'_, S>,
    shapes: &[ChartUserShape],
    frame: PlotRect,
) {
    for shape in shapes {
        if ops.exhausted() {
            return;
        }
        let Some(rect) = shape_rect(shape, frame) else {
            continue;
        };
        emit_body(ops, shape, rect);
        let Some(text) = &shape.text else {
            continue;
        };
        if shape.rotation_deg % 360.0 == 0.0 || text.upright || !ops.sink.turns_text() {
            emit_text(ops, text, rect);
            continue;
        }
        let rect = before_turn(shape, rect);
        let mut sink = Turned {
            sink: &mut *ops.sink,
            center: (rect.x + rect.w / 2.0, rect.y + rect.h / 2.0),
            degrees: shape.rotation_deg,
        };
        let mut turned = Emitter {
            sink: &mut sink,
            remaining: ops.remaining,
            estimated_text: ops.estimated_text,
        };
        emit_text(&mut turned, text, rect);
        (ops.remaining, ops.estimated_text) = (turned.remaining, turned.estimated_text);
    }
}

/// The middle of a text box above its baseline, in ems.
const TEXT_MIDDLE_EM: f64 = 0.34;

/// Turns the text and rules laid out flat in a shape about the shape's centre.
struct Turned<'a, S: PlotSink + ?Sized> {
    sink: &'a mut S,
    center: (f64, f64),
    degrees: f64,
}

impl<S: PlotSink + ?Sized> Turned<'_, S> {
    fn point(&self, x: f64, y: f64) -> (f64, f64) {
        let turn = self.degrees.to_radians();
        let (sin, cos) = (fmath::sin(turn), fmath::cos(turn));
        let (dx, dy) = (x - self.center.0, y - self.center.1);
        (
            self.center.0 + dx * cos - dy * sin,
            self.center.1 + dx * sin + dy * cos,
        )
    }

    fn push(&mut self, op: PlotOp, from_end: bool) -> bool {
        let op = match op {
            // Turned about its own middle, so the box has to be as wide as the text.
            PlotOp::Text {
                text,
                x,
                baseline_y,
                width,
                font,
                color,
                align,
                ..
            } => {
                let advance = self
                    .sink
                    .measure_text(&text, &font)
                    .filter(|advance| advance.is_finite() && *advance >= 0.0)
                    .unwrap_or_else(|| fallback_font_width(&text, &font));
                let middle = match align {
                    PlotTextAlign::Center => x + width / 2.0,
                    PlotTextAlign::Start if from_end => x + width - advance / 2.0,
                    PlotTextAlign::Start => x + advance / 2.0,
                };
                let rise = TEXT_MIDDLE_EM * font.size_px;
                let (x, y) = self.point(middle, baseline_y - rise);
                let width = advance + LABEL_TEXT_SLACK;
                PlotOp::Text {
                    text,
                    x: x - width / 2.0,
                    baseline_y: y + rise,
                    width,
                    font,
                    color,
                    align: PlotTextAlign::Center,
                    rotation_deg: self.degrees,
                }
            }
            PlotOp::Rect { x, y, w, h, fill } => {
                let corner = |x, y| {
                    let (x, y) = self.point(x, y);
                    GeometryPathCommand::Line { x, y }
                };
                let (start_x, start_y) = self.point(x, y);
                PlotOp::Path {
                    x,
                    y,
                    w,
                    h,
                    commands: vec![
                        GeometryPathCommand::Move {
                            x: start_x,
                            y: start_y,
                        },
                        corner(x + w, y),
                        corner(x + w, y + h),
                        corner(x, y + h),
                        GeometryPathCommand::Close,
                    ],
                    fill,
                    stroke: None,
                }
            }
            // Text is made of nothing else.
            op @ (PlotOp::Line { .. } | PlotOp::Path { .. }) => op,
        };
        self.sink.push_op(op)
    }
}

impl<S: PlotSink + ?Sized> PlotSink for Turned<'_, S> {
    fn accepts_more(&mut self) -> bool {
        self.sink.accepts_more()
    }

    fn measure_text(&mut self, text: &str, font: &PlotFont) -> Option<f64> {
        self.sink.measure_text(text, font)
    }

    fn push_op(&mut self, op: PlotOp) -> bool {
        self.push(op, false)
    }

    fn anchors_text_end(&self) -> bool {
        true
    }

    fn push_end_aligned_text(&mut self, op: PlotOp) -> bool {
        self.push(op, true)
    }
}

/// The box of `shape` before its turn. The anchor of a shape turned to its side holds the turned
/// box, a group the box before the turn.
fn before_turn(shape: &ChartUserShape, rect: PlotRect) -> PlotRect {
    let sideways = shape.bounds.is_none() && (45.0..135.0).contains(&(shape.rotation_deg % 180.0));
    if !sideways {
        return rect;
    }
    PlotRect {
        x: rect.x + (rect.w - rect.h) / 2.0,
        y: rect.y + (rect.h - rect.w) / 2.0,
        w: rect.h,
        h: rect.w,
    }
}

/// The shape's box in frame coordinates: a relative anchor scales with the
/// frame, an absolute one keeps its EMU size.
fn shape_rect(shape: &ChartUserShape, frame: PlotRect) -> Option<PlotRect> {
    let (x, y, w, h) = match shape.anchor {
        ChartUserShapeAnchor::Relative { x, y, to_x, to_y } => (
            frame.x + x * frame.w,
            frame.y + y * frame.h,
            (to_x - x) * frame.w,
            (to_y - y) * frame.h,
        ),
        ChartUserShapeAnchor::Absolute {
            x,
            y,
            cx_emu,
            cy_emu,
        } => (
            frame.x + x * frame.w,
            frame.y + y * frame.h,
            cx_emu / EMU_PER_PIXEL,
            cy_emu / EMU_PER_PIXEL,
        ),
    };
    let (x, y, w, h) = match shape.bounds {
        Some(bounds) => (
            x + bounds.x * w,
            y + bounds.y * h,
            bounds.w * w,
            bounds.h * h,
        ),
        None => (x, y, w, h),
    };
    // A horizontal or vertical line has an empty box.
    let (w, h) = if is_line(shape) && w >= 0.0 && h >= 0.0 {
        (w.max(MIN_LINE_BOX), h.max(MIN_LINE_BOX))
    } else {
        (w, h)
    };
    let fits = [x, y, w, h]
        .iter()
        .all(|value| value.is_finite() && value.abs() <= MAX_PLOT_COORD);
    (fits && w > 0.0 && h > 0.0).then_some(PlotRect { x, y, w, h })
}

/// The box a line lies flat in.
const MIN_LINE_BOX: f64 = 1.0;

fn is_line(shape: &ChartUserShape) -> bool {
    shape
        .geometry
        .as_deref()
        .is_some_and(|preset| preset.starts_with("line") || preset.contains("Connector"))
}

fn emit_body<S: PlotSink + ?Sized>(
    ops: &mut Emitter<'_, S>,
    shape: &ChartUserShape,
    rect: PlotRect,
) {
    let fill = shape
        .fill
        .as_ref()
        .map(plot_fill_from_model)
        .and_then(plot_fill_color)
        .map(|color| hex(&color));
    let stroke = shape
        .line
        .as_ref()
        .filter(|line| !line.none)
        .and_then(|line| {
            Some(PlotStroke {
                color: hex(line.color.as_deref()?),
                width: line_width(line.width_emu, 1.0),
            })
        });
    if fill.is_none() && stroke.is_none() {
        return;
    }
    let rect = before_turn(shape, rect);
    for outline in outlines(shape, rect.w / rect.h) {
        emit_outline(ops, shape, rect, outline, fill.as_ref(), stroke.as_ref());
    }
}

/// The paths of `shape` in fractions of its box, each with whether it is filled
/// and stroked: an arc or a bracket fills one path and strokes another.
fn outlines(shape: &ChartUserShape, aspect: f64) -> Vec<PresetGeometryPath> {
    let whole = |commands: Vec<GeometryPathCommand>| {
        let closed = commands
            .iter()
            .any(|command| matches!(command, GeometryPathCommand::Close));
        let fill = if closed || !shape.path.is_empty() {
            PresetPathFill::Normal
        } else {
            PresetPathFill::None
        };
        vec![PresetGeometryPath {
            commands,
            fill,
            stroke: true,
        }]
    };
    if !shape.path.is_empty() {
        return whole(shape.path.clone());
    }
    let geometry = shape.geometry.as_deref().unwrap_or("rect");
    let mut adjustments = preset_geometry_default_adjustments(geometry);
    adjustments.extend(shape.adjustments.iter().cloned());
    connector_geometry_for_rendering(geometry, &adjustments)
        .or_else(|| preset_geometry_to_path(geometry, &adjustments, aspect))
        .map(whole)
        .or_else(|| preset_geometry_layers(geometry, &adjustments, aspect))
        .unwrap_or_default()
}

fn emit_outline<S: PlotSink + ?Sized>(
    ops: &mut Emitter<'_, S>,
    shape: &ChartUserShape,
    rect: PlotRect,
    outline: PresetGeometryPath,
    fill: Option<&String>,
    stroke: Option<&PlotStroke>,
) {
    let fill = fill
        .filter(|_| outline.fill != PresetPathFill::None)
        .cloned();
    let stroke = stroke.filter(|_| outline.stroke).cloned();
    if fill.is_none() && stroke.is_none() {
        return;
    }
    let unit = outline.commands;
    let open = !unit
        .iter()
        .any(|command| matches!(command, GeometryPathCommand::Close));
    let turn = shape.rotation_deg.to_radians();
    let (sin, cos) = (fmath::sin(turn), fmath::cos(turn));
    let center = (rect.x + rect.w / 2.0, rect.y + rect.h / 2.0);
    let map = |x: f64, y: f64| {
        let x = if shape.flip_h { 1.0 - x } else { x };
        let y = if shape.flip_v { 1.0 - y } else { y };
        let flat = |length: f64| is_line(shape) && length <= MIN_LINE_BOX;
        let x = if flat(rect.w) { 0.0 } else { x };
        let y = if flat(rect.h) { 0.0 } else { y };
        let (x, y) = (rect.x + x * rect.w, rect.y + y * rect.h);
        if turn == 0.0 {
            return (x, y);
        }
        let (dx, dy) = (x - center.0, y - center.1);
        (
            center.0 + dx * cos - dy * sin,
            center.1 + dx * sin + dy * cos,
        )
    };
    let commands: Vec<GeometryPathCommand> = unit
        .into_iter()
        .map(|command| match command {
            GeometryPathCommand::Move { x, y } => {
                let (x, y) = map(x, y);
                GeometryPathCommand::Move { x, y }
            }
            GeometryPathCommand::Line { x, y } => {
                let (x, y) = map(x, y);
                GeometryPathCommand::Line { x, y }
            }
            GeometryPathCommand::Quad { cpx, cpy, x, y } => {
                let ((cpx, cpy), (x, y)) = (map(cpx, cpy), map(x, y));
                GeometryPathCommand::Quad { cpx, cpy, x, y }
            }
            GeometryPathCommand::Cubic {
                cp1x,
                cp1y,
                cp2x,
                cp2y,
                x,
                y,
            } => {
                let ((cp1x, cp1y), (cp2x, cp2y), (x, y)) =
                    (map(cp1x, cp1y), map(cp2x, cp2y), map(x, y));
                GeometryPathCommand::Cubic {
                    cp1x,
                    cp1y,
                    cp2x,
                    cp2y,
                    x,
                    y,
                }
            }
            GeometryPathCommand::Close => GeometryPathCommand::Close,
        })
        .collect();
    let heads = stroke
        .as_ref()
        .filter(|_| open)
        .map_or_else(Vec::new, |stroke| {
            arrow_heads(&commands, shape.arrows, stroke.width)
        });
    let color = stroke.as_ref().map(|stroke| stroke.color.clone());
    ops.push(PlotOp::Path {
        x: rect.x,
        y: rect.y,
        w: rect.w,
        h: rect.h,
        commands,
        fill: fill.unwrap_or_else(|| NO_FILL.to_owned()),
        stroke,
    });
    for head in heads {
        ops.push(PlotOp::Path {
            x: rect.x,
            y: rect.y,
            w: rect.w,
            h: rect.h,
            commands: head,
            fill: color.clone().unwrap_or_else(|| NO_FILL.to_owned()),
            stroke: None,
        });
    }
}

/// A filled triangle at each end of an open path that `arrows` asks for.
fn arrow_heads(
    commands: &[GeometryPathCommand],
    arrows: [bool; 2],
    width: f64,
) -> Vec<Vec<GeometryPathCommand>> {
    let points: Vec<(f64, f64)> = commands
        .iter()
        .flat_map(|command| match *command {
            GeometryPathCommand::Move { x, y } | GeometryPathCommand::Line { x, y } => {
                vec![(x, y)]
            }
            GeometryPathCommand::Quad { cpx, cpy, x, y } => vec![(cpx, cpy), (x, y)],
            GeometryPathCommand::Cubic {
                cp1x,
                cp1y,
                cp2x,
                cp2y,
                x,
                y,
            } => vec![(cp1x, cp1y), (cp2x, cp2y), (x, y)],
            GeometryPathCommand::Close => Vec::new(),
        })
        .collect();
    let head = |tip: (f64, f64), from: Option<&(f64, f64)>| {
        let from = from?;
        let (dx, dy) = (tip.0 - from.0, tip.1 - from.1);
        let length = (dx * dx + dy * dy).sqrt();
        let (ux, uy) = (dx / length, dy / length);
        let (long, half) = (width.max(2.0) * 3.0, width.max(2.0) * 1.5);
        let base = (tip.0 - ux * long, tip.1 - uy * long);
        Some(vec![
            GeometryPathCommand::Move { x: tip.0, y: tip.1 },
            GeometryPathCommand::Line {
                x: base.0 - uy * half,
                y: base.1 + ux * half,
            },
            GeometryPathCommand::Line {
                x: base.0 + uy * half,
                y: base.1 - ux * half,
            },
            GeometryPathCommand::Close,
        ])
    };
    let (Some(&first), Some(&last)) = (points.first(), points.last()) else {
        return Vec::new();
    };
    [
        arrows[0]
            .then(|| head(first, points.iter().find(|point| **point != first)))
            .flatten(),
        arrows[1]
            .then(|| head(last, points.iter().rfind(|point| **point != last)))
            .flatten(),
    ]
    .into_iter()
    .flatten()
    .collect()
}

/// A run of one style within a line, or an equation.
struct Piece {
    text: String,
    style: ResolvedText,
    width: f64,
    formula: Option<ShapeFormula>,
}

struct Line {
    pieces: Vec<Piece>,
    width: f64,
    /// The largest font on the line, or the paragraph's on an empty one.
    size: f64,
    align: TextAnchor,
}

impl Line {
    fn new(size: f64, align: TextAnchor) -> Self {
        Self {
            pieces: Vec::new(),
            width: 0.0,
            size,
            align,
        }
    }

    fn ascent(&self) -> f64 {
        self.formulas()
            .map(|formula| formula.ascent)
            .fold(TITLE_ASCENT_EM * self.size, f64::max)
    }

    fn height(&self) -> f64 {
        self.ascent()
            + self
                .formulas()
                .map(|formula| formula.depth)
                .fold((TITLE_LINE_EM - TITLE_ASCENT_EM) * self.size, f64::max)
    }

    fn formulas(&self) -> impl Iterator<Item = &ShapeFormula> {
        self.pieces
            .iter()
            .filter_map(|piece| piece.formula.as_ref())
    }

    /// Where text appended next begins, as a piece index and a byte offset.
    fn end(&self) -> (usize, usize) {
        self.pieces
            .len()
            .checked_sub(1)
            .map_or((0, 0), |last| (last, self.pieces[last].text.len()))
    }

    /// Moves the text from `start` on to a new line, so a word that began
    /// in an earlier run wraps whole.
    fn carry<S: PlotSink + ?Sized>(
        &mut self,
        ops: &mut Emitter<'_, S>,
        start: (usize, usize),
    ) -> Self {
        let (index, offset) = start;
        let mut tail = self.pieces.split_off(index);
        if let Some(first) = tail.first_mut().filter(|_| offset > 0) {
            let rest = first.text.split_off(offset);
            let head = std::mem::replace(&mut first.text, rest);
            first.width = text_advance(ops, &first.text, &first.style);
            self.pieces.push(Piece {
                width: text_advance(ops, &head, &first.style),
                text: head,
                style: first.style.clone(),
                formula: None,
            });
        }
        tail.retain(|piece| !piece.text.is_empty() || piece.formula.is_some());
        self.width = self.pieces.iter().map(|piece| piece.width).sum();
        Self {
            width: tail.iter().map(|piece| piece.width).sum(),
            pieces: tail,
            size: self.size,
            align: self.align,
        }
    }
}

fn emit_text<S: PlotSink + ?Sized>(
    ops: &mut Emitter<'_, S>,
    text: &ChartShapeText,
    rect: PlotRect,
) {
    let [left, top, right, bottom] = text.insets_emu.map(|emu| emu / EMU_PER_PIXEL);
    let (left, w) = inset_axis(left, right, rect.w);
    let (top, h) = inset_axis(top, bottom, rect.h);
    let inner = PlotRect {
        x: rect.x + left,
        y: rect.y + top,
        w,
        h,
    };
    let lines = layout_lines(ops, text, inner.w);
    let height: f64 = lines.iter().map(Line::height).sum();
    let mut line_top = match text.anchor.as_deref() {
        Some("ctr") => inner.y + (inner.h - height) / 2.0,
        Some("b") => inner.y + inner.h - height,
        _ => inner.y,
    };
    if let Some(first) = lines.first().filter(|_| inner.h == 0.0) {
        let baseline = line_top + first.ascent();
        line_top += baseline.clamp(rect.y, rect.y + rect.h) - baseline;
    }
    for line in lines {
        let baseline = line_top + line.ascent();
        line_top += line.height();
        emit_line(ops, line, inner, baseline);
    }
}

/// The leading inset and remaining length after fitting both insets to an axis.
fn inset_axis(start: f64, end: f64, length: f64) -> (f64, f64) {
    let total = start + end;
    if total > length {
        (length * (start / total), 0.0)
    } else {
        (start, length - total)
    }
}

/// Greedy word wrap of every paragraph into lines no wider than `width`; a
/// word wider than that keeps a line to itself.
fn layout_lines<S: PlotSink + ?Sized>(
    ops: &mut Emitter<'_, S>,
    text: &ChartShapeText,
    width: f64,
) -> Vec<Line> {
    let base = PlotTextStyle {
        color: Some(SHAPE_TEXT_COLOR),
        ..PlotTextStyle::default()
    };
    let mut lines = Vec::new();
    for paragraph in &text.paragraphs {
        let align = match paragraph.align.as_deref() {
            Some("ctr") => TextAnchor::Center,
            Some("r") => TextAnchor::End,
            _ => TextAnchor::Start,
        };
        let paragraph_size = plot_text_from_model(Some(&paragraph.style))
            .over(base)
            .resolve(SHAPE_TEXT_PX, 400)
            .font
            .size_px;
        let mut line = Line::new(paragraph_size, align);
        // Where the word still open at the line's end begins: a run can end
        // inside a word that the next run finishes.
        let mut open = None;
        for run in &paragraph.runs {
            let style = plot_text_from_model(Some(&run.style))
                .over(base)
                .resolve(SHAPE_TEXT_PX, 400);
            if let Some(formula) = &run.formula {
                if text.wrap && !line.pieces.is_empty() && line.width + formula.width > width {
                    lines.push(finish(ops, line));
                    line = Line::new(paragraph_size, align);
                }
                line.width += formula.width;
                line.pieces.push(Piece {
                    text: String::new(),
                    style,
                    width: formula.width,
                    formula: Some(formula.clone()),
                });
                open = None;
                continue;
            }
            for (index, segment) in run.text.split('\n').enumerate() {
                if index > 0 {
                    lines.push(finish(ops, line));
                    line = Line::new(paragraph_size, align);
                    open = None;
                }
                for word in segment.split_inclusive(char::is_whitespace) {
                    let trimmed = word.trim_end();
                    let mut start = open.unwrap_or_else(|| line.end());
                    if text.wrap
                        && !trimmed.is_empty()
                        && start != (0, 0)
                        && line.width + text_advance(ops, trimmed, &style) > width
                    {
                        let next = line.carry(ops, start);
                        lines.push(finish(ops, std::mem::replace(&mut line, next)));
                        start = (0, 0);
                    }
                    open = (trimmed.len() == word.len()).then_some(start);
                    let advance = text_advance(ops, word, &style);
                    line.width += advance;
                    match line.pieces.last_mut() {
                        Some(last) if last.style == style && last.formula.is_none() => {
                            last.text.push_str(word);
                            last.width += advance;
                        }
                        _ => line.pieces.push(Piece {
                            text: word.to_owned(),
                            style: style.clone(),
                            width: advance,
                            formula: None,
                        }),
                    }
                }
            }
        }
        lines.push(finish(ops, line));
    }
    lines
}

/// Sizes the line by its fonts and drops the trailing space it ends on, so it
/// aligns on its ink.
fn finish<S: PlotSink + ?Sized>(ops: &mut Emitter<'_, S>, mut line: Line) -> Line {
    if let Some(size) = line
        .pieces
        .iter()
        .map(|piece| piece.style.font.size_px)
        .reduce(f64::max)
    {
        line.size = size;
    }
    while let Some(last) = line.pieces.last_mut().filter(|last| last.formula.is_none()) {
        let trimmed = last.text.trim_end().len();
        if trimmed == 0 {
            line.width -= last.width;
            line.pieces.pop();
            continue;
        }
        if trimmed < last.text.len() {
            last.text.truncate(trimmed);
            let width = text_advance(ops, &last.text, &last.style);
            line.width -= last.width - width;
            last.width = width;
        }
        break;
    }
    line
}

fn emit_line<S: PlotSink + ?Sized>(
    ops: &mut Emitter<'_, S>,
    line: Line,
    inner: PlotRect,
    baseline: f64,
) {
    // A line wider than the box spills past it, as Excel lets it, rather than
    // being cut at the inset.
    let width = inner.w.max(line.width + LABEL_TEXT_SLACK);
    let x = match line.align {
        TextAnchor::Start => inner.x,
        TextAnchor::Center => inner.x + (inner.w - width) / 2.0,
        TextAnchor::End => inner.x + inner.w - width,
    };
    if let [piece] = line.pieces.as_slice()
        && piece.formula.is_none()
        && piece.text.chars().nth(MAX_LABEL_CHARS).is_none()
    {
        let (x, width) = match line.align {
            TextAnchor::End => (inner.x + inner.w - piece.width, piece.width),
            _ => (x, width),
        };
        push_text_aligned(
            ops,
            &piece.text,
            x,
            baseline,
            width,
            &piece.style,
            line.align,
        );
        return;
    }
    let mut cursor = match line.align {
        TextAnchor::Start => x,
        TextAnchor::Center => x + (width - line.width) / 2.0,
        TextAnchor::End => x + width - line.width,
    };
    for piece in line.pieces {
        if let Some(formula) = &piece.formula {
            emit_formula(ops, formula, &piece.style, cursor, baseline);
            cursor += piece.width;
            continue;
        }
        // A text op holds at most `MAX_LABEL_CHARS`, so a longer piece is
        // drawn in parts placed end to end.
        let mut rest = piece.text.as_str();
        while !rest.is_empty() {
            let end = rest
                .char_indices()
                .nth(MAX_LABEL_CHARS)
                .map_or(rest.len(), |(end, _)| end);
            let (part, tail) = rest.split_at(end);
            let advance = if part.len() == piece.text.len() {
                piece.width
            } else {
                text_advance(ops, part, &piece.style)
            };
            push_text_aligned(
                ops,
                part,
                cursor,
                baseline,
                (x + width - cursor).max(advance),
                &piece.style,
                TextAnchor::Start,
            );
            cursor += advance;
            rest = tail;
        }
    }
}

fn emit_formula<S: PlotSink + ?Sized>(
    ops: &mut Emitter<'_, S>,
    formula: &ShapeFormula,
    style: &ResolvedText,
    left: f64,
    baseline: f64,
) {
    for item in &formula.items {
        match item {
            ShapeFormulaItem::Text {
                text,
                x,
                y,
                size,
                width,
                italic,
                bold,
            } => {
                let mut style = style.clone();
                style.font.size_px = *size;
                style.font.italic = *italic;
                if *bold {
                    style.font.weight = 700;
                }
                // The layout's advances are estimates, which must not clip a glyph.
                let width = width + size / 2.0;
                push_text_aligned(
                    ops,
                    text,
                    left + x,
                    baseline + y,
                    width,
                    &style,
                    TextAnchor::Start,
                );
            }
            ShapeFormulaItem::Rule { x, y, w, h } => ops.push(PlotOp::Rect {
                x: left + x,
                y: baseline + y,
                w: *w,
                h: *h,
                fill: style.color.clone(),
            }),
        }
    }
}

/// Measured where the sink can, else Calibri's advances.
fn text_advance<S: PlotSink + ?Sized>(
    ops: &mut Emitter<'_, S>,
    text: &str,
    style: &ResolvedText,
) -> f64 {
    measured_text_width(text, style, ops).unwrap_or_else(|| fallback_font_width(text, &style.font))
}

#[cfg(test)]
mod tests {
    use super::*;
    use crate::chart::model::{ChartFill, ChartShapeParagraph, ChartShapeRun, ChartTextProperties};
    use crate::chart::{PlotChart, PlotTextAlign, plot_chart};

    fn outline(shape: ChartUserShape, w: f64, h: f64) -> Vec<Vec<GeometryPathCommand>> {
        let shape = ChartUserShape {
            line: Some(crate::chart::ChartLine {
                none: false,
                color: Some("#112233".to_owned()),
                width_emu: Some(EMU_PER_PIXEL),
            }),
            ..shape
        };
        plot(&[shape], w, h)
            .into_iter()
            .filter_map(|op| match op {
                PlotOp::Path { commands, .. } => Some(commands),
                _ => None,
            })
            .collect()
    }

    const WHOLE: ChartUserShapeAnchor = ChartUserShapeAnchor::Relative {
        x: 0.0,
        y: 0.0,
        to_x: 1.0,
        to_y: 1.0,
    };

    fn arrow() -> ChartUserShape {
        ChartUserShape {
            geometry: Some("line".to_owned()),
            arrows: [false, true],
            ..ChartUserShape::at(WHOLE)
        }
    }

    #[test]
    fn a_line_is_flipped_and_points_its_arrow() {
        let at = |x, y| GeometryPathCommand::Move { x, y };
        let to = |x, y| GeometryPathCommand::Line { x, y };
        let plain = outline(arrow(), 40.0, 30.0);
        assert_eq!(plain[0], [at(0.0, 0.0), to(40.0, 30.0)]);
        assert_eq!(plain[1][0], at(40.0, 30.0));
        let flipped = ChartUserShape {
            flip_h: true,
            ..arrow()
        };
        let flipped = outline(flipped, 40.0, 30.0);
        assert_eq!(flipped[0], [at(40.0, 0.0), to(0.0, 30.0)]);
        assert_eq!(flipped[1][0], at(0.0, 30.0));
    }

    #[test]
    fn a_quarter_turn_keeps_the_shape_in_its_anchor() {
        let turned = ChartUserShape {
            rotation_deg: 90.0,
            ..arrow()
        };
        let paths = outline(turned, 40.0, 30.0);
        let [
            GeometryPathCommand::Move { x: x1, y: y1 },
            GeometryPathCommand::Line { x: x2, y: y2 },
        ] = paths[0][..]
        else {
            panic!("{paths:?}");
        };
        for (found, expected) in [(x1, 40.0), (y1, 0.0), (x2, 0.0), (y2, 30.0)] {
            assert!((found - expected).abs() < 1e-9, "{paths:?}");
        }
    }

    #[test]
    fn a_quarter_turn_inside_a_group_turns_the_box() {
        let turned = ChartUserShape {
            geometry: Some("rect".to_owned()),
            rotation_deg: 90.0,
            bounds: Some(crate::chart::model::ChartManualLayout {
                x: 0.0,
                y: 0.4,
                w: 1.0,
                h: 0.2,
            }),
            ..ChartUserShape::at(WHOLE)
        };
        let (mut left, mut right) = (f64::INFINITY, f64::NEG_INFINITY);
        for command in &outline(turned, 100.0, 100.0)[0] {
            if let GeometryPathCommand::Move { x, .. } | GeometryPathCommand::Line { x, .. } =
                command
            {
                (left, right) = (left.min(*x), right.max(*x));
            }
        }
        assert!((right - left - 20.0).abs() < 1e-9, "{left} {right}");
    }

    #[test]
    fn text_turns_with_its_shape_unless_it_is_upright() {
        // The middle of the text and its turn.
        let drawn = |align: &str, degrees: f64, upright: bool| {
            let mut note = text_box(WHOLE, align, "label");
            note.rotation_deg = degrees;
            let text = note.text.as_mut().unwrap();
            (text.anchor, text.upright) = (Some("t".to_owned()), upright);
            let ops = plot(&[note], 400.0, 200.0);
            let Some(PlotOp::Text {
                x,
                baseline_y,
                width,
                font,
                rotation_deg,
                ..
            }) = ops.last()
            else {
                panic!("{ops:?}");
            };
            let middle = (x + width / 2.0, baseline_y - TEXT_MIDDLE_EM * font.size_px);
            (middle, width - LABEL_TEXT_SLACK, *rotation_deg)
        };
        let near = |found: (f64, f64), x: f64, y: f64| {
            assert!(
                (found.0 - x).abs() < 1e-6 && (found.1 - y).abs() < 1e-6,
                "{found:?}"
            );
        };
        let ((_, flat_y), _, _) = drawn("l", 0.0, false);
        let (middle, advance, turn) = drawn("l", 180.0, false);
        assert_eq!(turn, 180.0);
        near(middle, 400.0 - advance / 2.0, 200.0 - flat_y);
        let (middle, _, _) = drawn("r", 180.0, false);
        near(middle, advance / 2.0, 200.0 - flat_y);
        // The top of the box is on the right after a quarter turn, and the text starts at the top.
        let (middle, _, turn) = drawn("l", 90.0, false);
        assert_eq!(turn, 90.0);
        near(middle, 400.0 - flat_y, advance / 2.0);
        assert_eq!(drawn("l", 90.0, true), drawn("l", 0.0, false));
    }

    #[test]
    fn a_rule_of_an_equation_turns_with_its_shape() {
        let mut note = text_box(WHOLE, "l", "");
        note.rotation_deg = 180.0;
        let text = note.text.as_mut().unwrap();
        text.anchor = None;
        text.paragraphs[0].runs[0].formula = Some(ShapeFormula {
            width: 20.0,
            ascent: 60.0,
            depth: 5.0,
            items: vec![ShapeFormulaItem::Rule {
                x: 0.0,
                y: -4.0,
                w: 20.0,
                h: 1.0,
            }],
        });
        let ops = plot(&[note], 400.0, 200.0);
        let Some(PlotOp::Path { commands, .. }) = ops.last() else {
            panic!("{ops:?}");
        };
        let GeometryPathCommand::Move { x, y } = commands[0] else {
            panic!("{commands:?}");
        };
        assert!((x - 400.0).abs() < 1e-6 && (y - 144.0).abs() < 1e-6);
    }

    #[test]
    fn a_shape_takes_its_own_adjustments_and_path() {
        let rounded = |radius: Option<f64>| {
            let shape = ChartUserShape {
                geometry: Some("roundRect".to_owned()),
                adjustments: radius
                    .map(|radius| ("adj".to_owned(), radius))
                    .into_iter()
                    .collect(),
                ..ChartUserShape::at(WHOLE)
            };
            outline(shape, 40.0, 30.0)
        };
        assert_ne!(rounded(None), rounded(Some(40_000.0)));
        let custom = ChartUserShape {
            path: vec![
                GeometryPathCommand::Move { x: 0.5, y: 0.0 },
                GeometryPathCommand::Line { x: 1.0, y: 1.0 },
                GeometryPathCommand::Close,
            ],
            ..ChartUserShape::at(WHOLE)
        };
        assert_eq!(
            outline(custom, 40.0, 30.0),
            [[
                GeometryPathCommand::Move { x: 20.0, y: 0.0 },
                GeometryPathCommand::Line { x: 40.0, y: 30.0 },
                GeometryPathCommand::Close,
            ]]
        );
    }

    #[test]
    fn an_equation_makes_its_line_as_tall_as_it_is() {
        let baseline = |formula: Option<ShapeFormula>| {
            let mut note = text_box(WHOLE, "l", "label");
            let text = note.text.as_mut().unwrap();
            text.anchor = None;
            text.paragraphs[0].runs.push(ChartShapeRun {
                formula,
                ..ChartShapeRun::default()
            });
            baselines(&plot(&[note], 400.0, 200.0))
                .iter()
                .find(|(text, _)| *text == "label")
                .unwrap()
                .1
        };
        let formula = ShapeFormula {
            width: 20.0,
            ascent: 60.0,
            depth: 5.0,
            items: vec![ShapeFormulaItem::Rule {
                x: 0.0,
                y: -4.0,
                w: 20.0,
                h: 1.0,
            }],
        };
        assert_eq!(baseline(Some(formula)), 60.0);
        assert!(baseline(None) < 40.0);
    }

    fn text_box(anchor: ChartUserShapeAnchor, align: &str, text: &str) -> ChartUserShape {
        ChartUserShape {
            text: Some(ChartShapeText {
                paragraphs: vec![ChartShapeParagraph {
                    align: Some(align.to_owned()),
                    style: ChartTextProperties::default(),
                    runs: vec![ChartShapeRun {
                        text: text.to_owned(),
                        style: ChartTextProperties {
                            size_pt: Some(12.0),
                            bold: Some(true),
                            color: Some("#D9D9D9".to_owned()),
                            ..ChartTextProperties::default()
                        },
                        formula: None,
                    }],
                }],
                anchor: Some("ctr".to_owned()),
                insets_emu: [0.0; 4],
                wrap: true,
                upright: false,
            }),
            ..ChartUserShape::at(anchor)
        }
    }

    fn plot(shapes: &[ChartUserShape], w: f64, h: f64) -> Vec<PlotOp> {
        let chart = PlotChart {
            chart_type: "column",
            user_shapes: shapes,
            ..PlotChart::default()
        };
        plot_chart(
            &chart,
            PlotRect {
                x: 0.0,
                y: 0.0,
                w,
                h,
            },
        )
    }

    #[test]
    fn a_relative_text_box_scales_with_the_frame_and_draws_over_the_chart() {
        let label = text_box(
            ChartUserShapeAnchor::Relative {
                x: 0.1,
                y: 0.8,
                to_x: 0.3,
                to_y: 0.9,
            },
            "ctr",
            "Low",
        );
        let ops = plot(&[label], 400.0, 200.0);
        let Some(PlotOp::Text {
            text,
            x,
            baseline_y,
            width,
            font,
            color,
            align,
            ..
        }) = ops.last()
        else {
            panic!("the label is not the last op: {ops:?}");
        };
        assert_eq!(text, "Low");
        assert_eq!(*align, PlotTextAlign::Center);
        assert_eq!((*x, *width), (40.0, 80.0));
        assert!((160.0..180.0).contains(baseline_y), "{baseline_y}");
        assert_eq!((font.size_px, font.weight), (16.0, 700));
        assert_eq!(color, "#D9D9D9");
    }

    #[test]
    fn an_absolute_anchor_keeps_its_size_as_the_frame_grows() {
        let mut shape = text_box(
            ChartUserShapeAnchor::Absolute {
                x: 0.5,
                y: 0.5,
                cx_emu: 952_500.0,
                cy_emu: 476_250.0,
            },
            "l",
            "",
        );
        shape.fill = Some(ChartFill::Solid {
            color: "#FF0000".to_owned(),
        });
        for (w, h) in [(400.0, 200.0), (800.0, 400.0)] {
            let ops = plot(std::slice::from_ref(&shape), w, h);
            let Some(PlotOp::Path { commands, fill, .. }) = ops.last() else {
                panic!("the shape is not the last op: {ops:?}");
            };
            assert_eq!(fill, "#FF0000");
            let points = commands
                .iter()
                .filter_map(|command| match command {
                    GeometryPathCommand::Move { x, y } | GeometryPathCommand::Line { x, y } => {
                        Some((*x, *y))
                    }
                    _ => None,
                })
                .collect::<Vec<_>>();
            assert_eq!(
                points,
                [
                    (w / 2.0, h / 2.0),
                    (w / 2.0 + 100.0, h / 2.0),
                    (w / 2.0 + 100.0, h / 2.0 + 50.0),
                    (w / 2.0, h / 2.0 + 50.0),
                ]
            );
        }
    }

    #[test]
    fn default_insets_share_the_width_of_a_narrow_text_box() {
        let mut shape = text_box(
            ChartUserShapeAnchor::Absolute {
                x: 0.5,
                y: 0.5,
                cx_emu: 12.0 * EMU_PER_PIXEL,
                cy_emu: 40.0 * EMU_PER_PIXEL,
            },
            "l",
            "Narrow",
        );
        shape.text.as_mut().unwrap().insets_emu = [91_440.0, 45_720.0, 91_440.0, 45_720.0];
        let ops = plot(&[shape], 400.0, 200.0);
        let Some(PlotOp::Text { x, .. }) = ops.last() else {
            panic!("the label is not the last op: {ops:?}");
        };
        assert_eq!(*x, 206.0);
    }

    #[test]
    fn whitespace_after_an_overlong_word_stays_on_its_line() {
        for width in [36.0, 60.0] {
            let note = text_box(
                ChartUserShapeAnchor::Absolute {
                    x: 0.0,
                    y: 0.0,
                    cx_emu: width * EMU_PER_PIXEL,
                    cy_emu: 100.0 * EMU_PER_PIXEL,
                },
                "l",
                "Superlongword  next",
            );
            let ops = plot(&[note], 400.0, 200.0);
            let lines = ops
                .iter()
                .filter_map(|op| match op {
                    PlotOp::Text {
                        text, baseline_y, ..
                    } => Some((text.as_str(), *baseline_y)),
                    _ => None,
                })
                .collect::<Vec<_>>();
            let [("Superlongword", first), ("next", second)] = lines.as_slice() else {
                panic!("unexpected lines: {lines:?}");
            };
            assert!((second - first - TITLE_LINE_EM * 16.0).abs() < 1e-9);
        }
    }

    #[test]
    fn trailing_whitespace_runs_keep_single_piece_alignment() {
        let mut shape = text_box(
            ChartUserShapeAnchor::Relative {
                x: 0.1,
                y: 0.5,
                to_x: 0.6,
                to_y: 1.0,
            },
            "ctr",
            "Centered ",
        );
        let paragraph = &mut shape.text.as_mut().unwrap().paragraphs[0];
        paragraph.runs.push(ChartShapeRun {
            text: "  ".to_owned(),
            ..ChartShapeRun::default()
        });
        let ops = plot(&[shape], 400.0, 200.0);
        let Some(PlotOp::Text { text, align, .. }) = ops.last() else {
            panic!("the label is not the last op: {ops:?}");
        };
        assert_eq!(text, "Centered");
        assert_eq!(*align, PlotTextAlign::Center);
    }

    #[test]
    fn text_wraps_inside_the_box_and_keeps_its_paragraph_alignment() {
        let note = text_box(
            ChartUserShapeAnchor::Relative {
                x: 0.0,
                y: 0.0,
                to_x: 0.25,
                to_y: 1.0,
            },
            "r",
            "alpha beta gamma delta",
        );
        let ops = plot(&[note], 400.0, 200.0);
        let lines = ops
            .iter()
            .filter_map(|op| match op {
                PlotOp::Text {
                    text,
                    x,
                    baseline_y,
                    width,
                    ..
                } => Some((text.as_str(), *x, *baseline_y, *width)),
                _ => None,
            })
            .collect::<Vec<_>>();
        assert!(lines.len() > 1, "{lines:?}");
        assert_eq!(
            lines
                .iter()
                .map(|line| line.0)
                .collect::<Vec<_>>()
                .join(" "),
            "alpha beta gamma delta"
        );
        for pair in lines.windows(2) {
            assert!(pair[1].2 > pair[0].2, "{lines:?}");
        }
        for (_, x, _, width) in lines {
            assert!(
                x >= 0.0 && (x + width - 100.0).abs() < 1e-9,
                "{x} + {width}"
            );
        }
    }

    #[test]
    fn a_word_split_across_runs_wraps_whole() {
        let mut note = text_box(
            ChartUserShapeAnchor::Absolute {
                x: 0.0,
                y: 0.0,
                cx_emu: 70.0 * EMU_PER_PIXEL,
                cy_emu: 100.0 * EMU_PER_PIXEL,
            },
            "l",
            "aaaa hel",
        );
        let paragraph = &mut note.text.as_mut().unwrap().paragraphs[0];
        paragraph.runs.push(ChartShapeRun {
            text: "lo".to_owned(),
            style: ChartTextProperties {
                size_pt: Some(12.0),
                italic: Some(true),
                ..ChartTextProperties::default()
            },
            formula: None,
        });
        let ops = plot(&[note], 400.0, 200.0);
        let lines = baselines(&ops);
        let [("aaaa", first), ("hel", second), ("lo", third)] = lines.as_slice() else {
            panic!("unexpected lines: {lines:?}");
        };
        assert!(second > first, "{lines:?}");
        assert_eq!(second, third, "{lines:?}");
    }

    #[test]
    fn an_unwrapped_line_longer_than_a_text_op_draws_all_its_text() {
        let long = "word ".repeat(60);
        let mut note = text_box(
            ChartUserShapeAnchor::Relative {
                x: 0.0,
                y: 0.0,
                to_x: 0.25,
                to_y: 1.0,
            },
            "l",
            &long,
        );
        note.text.as_mut().unwrap().wrap = false;
        let ops = plot(&[note], 400.0, 200.0);
        let parts = ops
            .iter()
            .filter_map(|op| match op {
                PlotOp::Text { text, x, .. } => Some((text.as_str(), *x)),
                _ => None,
            })
            .collect::<Vec<_>>();
        assert!(parts.len() > 1, "{parts:?}");
        assert_eq!(
            parts.iter().map(|part| part.0).collect::<String>(),
            long.trim_end()
        );
        for pair in parts.windows(2) {
            assert!(pair[1].1 > pair[0].1, "{parts:?}");
        }
    }

    fn baselines(ops: &[PlotOp]) -> Vec<(&str, f64)> {
        ops.iter()
            .filter_map(|op| match op {
                PlotOp::Text {
                    text, baseline_y, ..
                } => Some((text.as_str(), *baseline_y)),
                _ => None,
            })
            .collect()
    }

    #[test]
    fn lines_of_a_box_without_inner_height_keep_their_spacing() {
        let mut note = text_box(
            ChartUserShapeAnchor::Relative {
                x: 0.0,
                y: 0.0,
                to_x: 0.25,
                to_y: 0.05,
            },
            "l",
            "alpha beta gamma delta",
        );
        let text = note.text.as_mut().unwrap();
        text.insets_emu = [0.0, 100_000.0, 0.0, 100_000.0];
        text.anchor = Some("t".to_owned());
        let ops = plot(&[note], 400.0, 200.0);
        let lines = baselines(&ops);
        assert!(lines.len() > 1, "{lines:?}");
        assert!(lines.iter().all(|line| line.1.is_finite()), "{lines:?}");
        for pair in lines.windows(2) {
            assert!(pair[1].1 > pair[0].1, "{lines:?}");
        }
    }

    #[test]
    fn a_blank_line_keeps_the_height_of_its_whitespace_run() {
        let below = |size_pt: f64| {
            let mut note = text_box(
                ChartUserShapeAnchor::Relative {
                    x: 0.0,
                    y: 0.0,
                    to_x: 1.0,
                    to_y: 1.0,
                },
                "l",
                "Below",
            );
            let text = note.text.as_mut().unwrap();
            text.anchor = Some("t".to_owned());
            text.paragraphs.insert(
                0,
                ChartShapeParagraph {
                    align: None,
                    style: ChartTextProperties::default(),
                    runs: vec![ChartShapeRun {
                        text: "   ".to_owned(),
                        style: ChartTextProperties {
                            size_pt: Some(size_pt),
                            ..ChartTextProperties::default()
                        },
                        formula: None,
                    }],
                },
            );
            let ops = plot(&[note], 400.0, 200.0);
            let lines = baselines(&ops);
            lines
                .iter()
                .find(|line| line.0 == "Below")
                .map(|line| line.1)
                .unwrap()
        };
        assert!(below(24.0) > below(12.0) + 10.0);
    }
}
