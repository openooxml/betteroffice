//! The shapes of a chart's `c:userShapes` part, laid over the finished chart.

use super::{
    EMU_PER_PIXEL, Emitter, LABEL_TEXT_SLACK, MAX_LABEL_CHARS, MAX_PLOT_COORD, PlotOp, PlotRect,
    PlotSink, PlotStroke, PlotTextStyle, ResolvedText, TITLE_ASCENT_EM, TITLE_LINE_EM, TextAnchor,
    fallback_font_width, hex, line_width, measured_text_width, plot_fill_color,
    plot_fill_from_model, plot_text_from_model, push_text_aligned,
};
use crate::GeometryPathCommand;
use crate::chart::model::{ChartShapeText, ChartUserShape, ChartUserShapeAnchor};
use crate::geometry::{preset_geometry_default_adjustments, preset_geometry_to_path};

/// Excel's text box text where nothing sets it: 11 pt black.
const SHAPE_TEXT_PX: f64 = 11.0 * 4.0 / 3.0;
const SHAPE_TEXT_COLOR: &str = "000000";
/// Paints a path that only strokes.
const NO_FILL: &str = "#FFFFFF00";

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
        if let Some(text) = &shape.text {
            emit_text(ops, text, rect);
        }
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
    let fits = [x, y, w, h]
        .iter()
        .all(|value| value.is_finite() && value.abs() <= MAX_PLOT_COORD);
    (fits && w > 0.0 && h > 0.0).then_some(PlotRect { x, y, w, h })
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
    let geometry = shape.geometry.as_deref().unwrap_or("rect");
    let Some(unit) = preset_geometry_to_path(
        geometry,
        &preset_geometry_default_adjustments(geometry),
        rect.w / rect.h,
    ) else {
        return;
    };
    let map = |x: f64, y: f64| (rect.x + x * rect.w, rect.y + y * rect.h);
    let commands = unit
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
    ops.push(PlotOp::Path {
        x: rect.x,
        y: rect.y,
        w: rect.w,
        h: rect.h,
        commands,
        fill: fill.unwrap_or_else(|| NO_FILL.to_owned()),
        stroke,
    });
}

/// A run of one style within a line.
struct Piece {
    text: String,
    style: ResolvedText,
    width: f64,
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
            });
        }
        tail.retain(|piece| !piece.text.is_empty());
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
    let height: f64 = lines.iter().map(|line| TITLE_LINE_EM * line.size).sum();
    let mut line_top = match text.anchor.as_deref() {
        Some("ctr") => inner.y + (inner.h - height) / 2.0,
        Some("b") => inner.y + inner.h - height,
        _ => inner.y,
    };
    if let Some(first) = lines.first().filter(|_| inner.h == 0.0) {
        let baseline = line_top + TITLE_ASCENT_EM * first.size;
        line_top += baseline.clamp(rect.y, rect.y + rect.h) - baseline;
    }
    for line in lines {
        let baseline = line_top + TITLE_ASCENT_EM * line.size;
        line_top += TITLE_LINE_EM * line.size;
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
                        Some(last) if last.style == style => {
                            last.text.push_str(word);
                            last.width += advance;
                        }
                        _ => line.pieces.push(Piece {
                            text: word.to_owned(),
                            style: style.clone(),
                            width: advance,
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
    while let Some(last) = line.pieces.last_mut() {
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

    fn text_box(anchor: ChartUserShapeAnchor, align: &str, text: &str) -> ChartUserShape {
        ChartUserShape {
            anchor,
            bounds: None,
            geometry: None,
            fill: None,
            line: None,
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
                    }],
                }],
                anchor: Some("ctr".to_owned()),
                insets_emu: [0.0; 4],
                wrap: true,
            }),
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
            style: ChartTextProperties::default(),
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
