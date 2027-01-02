use std::ops::Range;

use ooxml_text::{BaseDirection, bidi_paragraphs, visual_order_for_levels};

use super::*;

pub(crate) struct FontFace {
    pub data: std::sync::Arc<[u8]>,
    pub bold: bool,
    pub italic: bool,
    pub id: FontId,
    pub info: FaceInfo,
}

/// The faces a workbook's runs draw with, in one store, and the outlines
/// built from them.
#[derive(Default)]
pub struct FontStack {
    pub(crate) store: FontStore,
    pub(crate) cache: RefCell<GlyphCache>,
}

/// Part of a line that one face draws: its text in reading order, its glyphs from left to right.
struct Segment<'a> {
    face: usize,
    start: usize,
    text: &'a str,
    glyphs: Vec<ShapedGlyph>,
}

/// How a piece in a style of its own stands in its line.
#[derive(Clone, Copy, Default)]
pub(crate) struct InLine<'a> {
    /// The one direction of all its text, controls in the line heeded; `None` for a text of its
    /// own, which takes its directions from its letters.
    pub direction: Option<ShapeDirection>,
    /// Whether the line of a text of its own runs from right to left.
    pub rtl: bool,
    /// The letters next to it, which it joins with.
    pub around: ShapeContext<'a>,
}

/// A piece of a line in one face and one writing direction.
struct Piece {
    face: usize,
    text: Range<usize>,
    direction: ShapeDirection,
}

/// The parts of a line, or of a piece of it, from left to right.
fn segments<'a>(
    faces: &[FontFace],
    stack: &FontStack,
    text: &'a str,
    line: InLine<'_>,
) -> Vec<Segment<'a>> {
    let shaped = |face, text: &str, direction, around| {
        with_face(faces, stack, face, |face| {
            shape_towards(face, text, direction, around)
        })
    };
    let falls = line.rtl || line.direction == Some(ShapeDirection::Rtl);
    if !falls && !xlsx_render::has_right_to_left(text) {
        let mut start = 0;
        let parts = by_face(faces, stack, text).into_iter();
        return parts
            .map(|(face, text)| {
                let part = Segment {
                    face,
                    start,
                    text,
                    glyphs: shaped(face, text, ShapeDirection::Auto, ShapeContext::default()),
                };
                start += text.len();
                part
            })
            .collect();
    }
    let pieces = visual_pieces(faces, stack, text, line);
    let mut segments = Vec::new();
    for neighbours in pieces.chunk_by(|a, b| a.face == b.face) {
        for part in text_parts(neighbours) {
            let start = part.iter().map(|piece| piece.text.start).min();
            let start = start.unwrap_or(0);
            let mut glyphs = Vec::new();
            for piece in part {
                let offset = (piece.text.start - start) as u32;
                let (first, last) = (piece.text.start == 0, piece.text.end == text.len());
                let around = ShapeContext {
                    before: if first { line.around.before } else { "" },
                    after: if last { line.around.after } else { "" },
                };
                let part = &text[piece.text.clone()];
                let shaped = shaped(piece.face, part, piece.direction, around);
                glyphs.extend(shaped.into_iter().map(|glyph| ShapedGlyph {
                    cluster: glyph.cluster + offset,
                    ..glyph
                }));
            }
            let length: usize = part.iter().map(|piece| piece.text.len()).sum();
            segments.push(Segment {
                face: part[0].face,
                start,
                text: &text[start..start + length],
                glyphs,
            });
        }
    }
    segments
}

/// Cuts pieces that are neighbours on the line where they are apart in the text.
fn text_parts(pieces: &[Piece]) -> Vec<&[Piece]> {
    let mut reading: Vec<_> = (0..pieces.len()).collect();
    reading.sort_unstable_by_key(|&index| pieces[index].text.start);
    let mut stretch = vec![0; pieces.len()];
    for pair in reading.windows(2) {
        let apart = pieces[pair[0]].text.end != pieces[pair[1]].text.start;
        stretch[pair[1]] = stretch[pair[0]] + usize::from(apart);
    }
    let mut parts = Vec::new();
    let mut rest = pieces;
    for same in stretch.chunk_by(|a, b| a == b) {
        let (part, after) = rest.split_at(same.len());
        parts.push(part);
        rest = after;
    }
    parts
}

fn visual_pieces(
    faces: &[FontFace],
    stack: &FontStack,
    text: &str,
    line: InLine<'_>,
) -> Vec<Piece> {
    let mut runs = Vec::new();
    let base = if line.rtl {
        BaseDirection::Rtl
    } else {
        BaseDirection::Ltr
    };
    if let Some(direction) = line.direction {
        runs.push((0..text.len(), direction));
    } else {
        for paragraph in bidi_paragraphs(text, base) {
            let levels: Vec<_> = paragraph.runs.iter().map(|run| run.level).collect();
            runs.extend(visual_order_for_levels(&levels).into_iter().map(|index| {
                let run = paragraph.runs[index];
                let direction = if run.is_rtl() {
                    ShapeDirection::Rtl
                } else {
                    ShapeDirection::Ltr
                };
                (run.start..run.end, direction)
            }));
        }
    }
    let mut pieces = Vec::new();
    for (run, direction) in runs {
        let first = pieces.len();
        let mut start = run.start;
        for (face, part) in by_face(faces, stack, &text[run]) {
            let text = start..start + part.len();
            start = text.end;
            pieces.push(Piece {
                face,
                text,
                direction,
            });
        }
        if direction == ShapeDirection::Rtl {
            pieces[first..].reverse();
        }
    }
    pieces
}

fn by_face<'a>(faces: &[FontFace], stack: &FontStack, text: &'a str) -> Vec<(usize, &'a str)> {
    let mut segments: Vec<(usize, &str)> = Vec::new();
    let mut start = 0;
    for (offset, cluster) in text.grapheme_indices(true) {
        let index = faces
            .iter()
            .position(|face| {
                cluster.chars().all(|ch| {
                    ch.is_control()
                        || ch.is_whitespace()
                        || matches!(ch as u32, 0x200b..=0x200f | 0xfe00..=0xfe0f)
                        || stack.store.glyph_id(face.id, ch).ok().flatten().is_some()
                })
            })
            .unwrap_or(usize::MAX);
        if let Some((previous, _)) = segments.last()
            && *previous == index
        {
            segments.last_mut().unwrap().1 = &text[start..offset + cluster.len()];
        } else {
            start = offset;
            segments.push((index, &text[offset..offset + cluster.len()]));
        }
    }
    segments
}

/// Runs `paint` with the face at `index` in `faces`, or with the embedded
/// carlito when no face there covers the text.
fn with_face<R>(
    faces: &[FontFace],
    stack: &FontStack,
    index: usize,
    paint: impl FnOnce(RunFace<'_>) -> R,
) -> R {
    match faces.get(index) {
        Some(face) => paint(RunFace {
            #[cfg(feature = "pdf")]
            data: &face.data,
            store: &stack.store,
            id: face.id,
            info: face.info,
            cache: &stack.cache,
        }),
        None => with_embedded(paint),
    }
}

fn segment_width(face: RunFace<'_>, glyphs: &[ShapedGlyph], size: f32) -> f32 {
    total_advance(glyphs) as f32 * size * PX_PER_PT / face.units_per_em() as f32
}

pub(crate) fn measure_text_with_fonts(
    faces: &[FontFace],
    stack: &FontStack,
    text: &str,
    size: f32,
) -> f32 {
    measure_piece(faces, stack, text, size, InLine::default())
}

/// [`measure_text_with_fonts`] for a piece of a line.
pub(crate) fn measure_piece(
    faces: &[FontFace],
    stack: &FontStack,
    text: &str,
    size: f32,
    line: InLine<'_>,
) -> f32 {
    if faces.is_empty() {
        return measure_text(text, size);
    }
    segments(faces, stack, text, line)
        .into_iter()
        .map(|segment| {
            with_face(faces, stack, segment.face, |face| {
                segment_width(face, &segment.glyphs, size)
            })
        })
        .sum()
}

/// a single-line text run; `x`/`y` are the align anchor and alphabetic baseline.
#[derive(Clone, Copy)]
pub struct TextRun<'a> {
    pub faces: &'a [FontFace],
    pub stack: &'a FontStack,
    pub x: f32,
    pub y: f32,
    pub text: &'a str,
    pub font_size_pt: f32,
    pub color: Color,
    pub align: Align,
    pub clip: &'a DlRect,
    pub bold: bool,
    pub italic: bool,
    pub underline: bool,
    /// `underline` draws two lines.
    pub double_underline: bool,
    pub strike: bool,
    pub highlight: Option<Color>,
    pub dashed_underline: bool,
    /// The line runs from right to left.
    pub rtl: bool,
}

impl TextRun<'_> {
    fn line(&self) -> InLine<'static> {
        InLine {
            rtl: self.rtl,
            ..InLine::default()
        }
    }

    /// What `text` measures as a line of this one's fonts and direction, as it is painted.
    pub(crate) fn measure(&self, text: &str) -> f32 {
        measure_piece(self.faces, self.stack, text, self.font_size_pt, self.line())
    }
}

/// paint one shaped, single-line run, clipped strictly to the run's clip rect.
pub fn paint_text(pixmap: &mut impl TextTarget, run: &TextRun) {
    paint_piece(pixmap, run, run.line());
}

/// [`paint_text`] for a piece of a line.
pub(crate) fn paint_piece(pixmap: &mut impl TextTarget, run: &TextRun, line: InLine<'_>) {
    pixmap.line_begins();
    if run.faces.is_empty() {
        with_embedded(|face| paint_text_face(pixmap, run, &shape(face, run.text), face));
        return;
    }
    let segments = segments(run.faces, run.stack, run.text, line);
    let advances: Vec<f32> = segments
        .iter()
        .map(|segment| {
            with_face(run.faces, run.stack, segment.face, |face| {
                segment_width(face, &segment.glyphs, run.font_size_pt)
            })
        })
        .collect();
    let width: f32 = advances.iter().sum();
    let mut x = match run.align {
        Align::Left => run.x,
        Align::Center => run.x - width / 2.0,
        Align::Right => run.x - width,
    };
    for (segment, advance) in segments.iter().zip(advances) {
        pixmap.text_starts_at(segment.start);
        let selected = run.faces.get(segment.face);
        let part = TextRun {
            x,
            text: segment.text,
            align: Align::Left,
            bold: run.bold && selected.is_none_or(|face| !face.bold),
            italic: run.italic && selected.is_none_or(|face| !face.italic),
            ..*run
        };
        with_face(run.faces, run.stack, segment.face, |face| {
            paint_text_face(pixmap, &part, &segment.glyphs, face);
        });
        x += advance;
    }
}

fn paint_text_face(
    pixmap: &mut impl TextTarget,
    run: &TextRun,
    glyphs: &[ShapedGlyph],
    face: RunFace<'_>,
) {
    if run.clip.w <= 0.0 || run.clip.h <= 0.0 {
        return;
    }

    let scale = run.font_size_pt * PX_PER_PT / face.units_per_em() as f32;

    let total = total_advance(glyphs);
    let pen = match run.align {
        Align::Left => run.x,
        Align::Center => run.x - total as f32 * scale / 2.0,
        Align::Right => run.x - total as f32 * scale,
    };

    let mut paint = Paint::default();
    paint.set_color(run.color);
    paint.anti_alias = true;

    // tiny-skia mask clipping costs O(pixmap) per run; runs inside the clip
    // paint directly, overflowing runs paint into a scratch and blit.
    let ascent = face.ascender() as f32 * scale;
    let descent = face.descender() as f32 * scale;
    let run_width = total as f32 * scale;
    // Made bold, the outlines reach past the letters' own box.
    let reach = if run.bold {
        run.font_size_pt * PX_PER_PT * EMBOLDEN_EM_PER_SIDE
    } else {
        0.0
    };
    let fully_inside = pen - reach >= run.clip.x
        && pen + run_width + reach <= run.clip.x + run.clip.w
        && run.y - ascent - reach >= run.clip.y
        && run.y - descent + reach <= run.clip.y + run.clip.h;

    if fully_inside {
        paint_run(
            pixmap, face, glyphs, pen, run, scale, &paint, run_width, 0.0, 0.0,
        );
        return;
    }

    pixmap.clipped(run.clip, |scratch, ox, oy| {
        paint_run(
            scratch, face, glyphs, pen, run, scale, &paint, run_width, ox, oy,
        );
    });
}

pub fn paint_rotated_text(
    pixmap: &mut impl TextTarget,
    run: &TextRun,
    deg: f32,
    cell: &DlRect,
    valign: TextValign,
    number_format: Option<&NumberFormatLayout>,
) {
    if run.clip.w <= 0.0 || run.clip.h <= 0.0 || cell.w <= 0.0 || cell.h <= 0.0 {
        return;
    }
    with_face(run.faces, run.stack, 0, |face| {
        paint_rotated_text_with_face(pixmap, run, deg, cell, valign, number_format, face)
    });
}

fn paint_rotated_text_with_face(
    pixmap: &mut impl TextTarget,
    run: &TextRun,
    deg: f32,
    cell: &DlRect,
    valign: TextValign,
    number_format: Option<&NumberFormatLayout>,
    face: RunFace<'_>,
) {
    let scale = run.font_size_pt * PX_PER_PT / face.units_per_em() as f32;
    let (segments, run_width) = match number_format {
        Some(layout) => {
            let mut effective = layout.clone();
            effective.left = 0.0;
            effective.width = rotated_available_length(cell, deg, run.font_size_pt);
            let mut raw: Vec<(String, f32)> = Vec::new();
            let fits = xlsx_render::number_format::paint_number_format_with_limit(
                run.text,
                &effective,
                run.align,
                None,
                pixmap.fill_limit(),
                |literal| run.measure(literal),
                |literal, x| raw.push((literal.to_owned(), x)),
            );
            if !fits {
                pixmap.fill_limit_exceeded();
                return;
            }
            if raw.is_empty() {
                (vec![(run.text.to_owned(), 0.0)], run.measure(run.text))
            } else {
                let min_x = raw.iter().map(|(_, x)| *x).fold(f32::INFINITY, f32::min);
                let max_x = raw
                    .iter()
                    .map(|(text, x)| x + run.measure(text))
                    .fold(f32::NEG_INFINITY, f32::max);
                let segments = raw
                    .into_iter()
                    .map(|(text, x)| (text, x - min_x))
                    .collect::<Vec<_>>();
                (segments, (max_x - min_x).max(0.0))
            }
        }
        None => (vec![(run.text.to_owned(), 0.0)], run.measure(run.text)),
    };
    let ascent = face.ascender() as f32 * scale;
    let descent = -face.descender() as f32 * scale;
    let line_h = ascent + descent;
    let a = -deg.to_radians();
    let (sin, cos) = fmath::sin_cos(a);
    let bbox_w = (run_width * cos).abs() + (line_h * sin).abs();
    let bbox_h = (run_width * sin).abs() + (line_h * cos).abs();
    let bbox_left = match run.align {
        Align::Left => cell.x,
        Align::Center => cell.x + (cell.w - bbox_w) / 2.0,
        Align::Right => cell.x + cell.w - bbox_w,
    };
    let bbox_top = match valign {
        TextValign::Top => cell.y,
        TextValign::Center => cell.y + (cell.h - bbox_h) / 2.0,
        TextValign::Bottom => cell.y + cell.h - bbox_h,
    };
    let cx = bbox_left + bbox_w / 2.0;
    let cy = bbox_top + bbox_h / 2.0;
    let mut paint = Paint::default();
    paint.set_color(run.color);
    paint.anti_alias = true;
    let center_y_local = (-ascent + descent) / 2.0;
    pixmap.clipped(run.clip, |scratch, ox, oy| {
        let rotation = Rotation {
            cos,
            sin,
            cx,
            cy,
            ox,
            oy,
        };
        if let Some(color) = run.highlight {
            let mut hp = Paint::default();
            hp.set_color(color);
            if let Some(rect) = Rect::from_xywh(
                -run_width / 2.0 - 2.0,
                -ascent - center_y_local - 1.0,
                run_width + 4.0,
                line_h + 2.0,
            ) {
                let transform = Transform::from_row(cos, sin, -sin, cos, cx - ox, cy - oy);
                scratch.bar(rect, color, &hp, transform);
            }
        }
        for (segment, segment_offset) in &segments {
            let mut span_offset = *segment_offset;
            scratch.line_begins();
            for segment in self::segments(run.faces, run.stack, segment, run.line()) {
                scratch.text_starts_at(segment.start);
                let selected = run.faces.get(segment.face);
                let advance = with_face(run.faces, run.stack, segment.face, |face| {
                    let scale = run.font_size_pt * PX_PER_PT / face.units_per_em() as f32;
                    let part = TextRun {
                        text: segment.text,
                        bold: run.bold && selected.is_none_or(|face| !face.bold),
                        italic: run.italic && selected.is_none_or(|face| !face.italic),
                        ..*run
                    };
                    let mut pen = 0.0_f32;
                    let positions = segment.glyphs.iter().map(|pos| {
                        let x = span_offset + pen + pos.x_offset * scale - run_width / 2.0;
                        let y = -pos.y_offset * scale - center_y_local;
                        pen += pos.x_advance * scale;
                        (pos, x, y)
                    });
                    scratch.glyphs(face, &part, scale, &paint, Some(rotation), positions);
                    pen
                });
                span_offset += advance;
            }
        }
        if run.underline || run.strike || run.dashed_underline {
            let em = face.units_per_em() as f32;
            let mut bar = |center_up: f32, thickness: f32| {
                let h = (thickness * scale).max(0.5);
                let y_local = -center_up * scale - center_y_local;
                if let Some(rect) =
                    Rect::from_xywh(-run_width / 2.0, y_local - h / 2.0, run_width, h)
                {
                    let transform = Transform::from_row(cos, sin, -sin, cos, cx - ox, cy - oy);
                    scratch.bar(rect, run.color, &paint, transform);
                }
            };
            if run.underline || run.dashed_underline {
                let m = face.underline_metrics();
                let pos = m.map(|m| m.0 as f32).unwrap_or(-0.1 * em);
                let thick = m.map(|m| m.1 as f32).unwrap_or(0.05 * em);
                bar(pos, thick);
                if run.underline && run.double_underline {
                    bar(second_underline(pos, thick, scale), thick);
                }
            }
            if run.strike {
                let m = face.strikeout_metrics();
                bar(
                    m.map(|m| m.0 as f32).unwrap_or(0.26 * em),
                    m.map(|m| m.1 as f32).unwrap_or(0.05 * em),
                );
            }
        }
    });
}

pub fn paint_stacked_text(
    pixmap: &mut impl TextTarget,
    run: &TextRun,
    cell: &DlRect,
    valign: TextValign,
) {
    if run.clip.w <= 0.0 || run.clip.h <= 0.0 {
        return;
    }
    let line_h = stacked_line_height(run.font_size_pt);
    let ascent = run.font_size_pt * PX_PER_PT * STACKED_ASCENT_RATIO;
    let count = run.text.graphemes(true).count();
    let total_h = count as f32 * line_h;
    let top = match valign {
        TextValign::Top => cell.y,
        TextValign::Center => cell.y + (cell.h - total_h) / 2.0,
        TextValign::Bottom => cell.y + cell.h - total_h,
    };
    let clip_top = run.clip.y;
    let clip_bottom = run.clip.y + run.clip.h;
    for (i, cluster) in run.text.graphemes(true).enumerate() {
        let line_top = top + i as f32 * line_h;
        if line_top + line_h <= clip_top || line_top >= clip_bottom {
            continue;
        }
        let w = measure_text_with_fonts(run.faces, run.stack, cluster, run.font_size_pt);
        let x = match run.align {
            Align::Left => cell.x,
            Align::Center => cell.x + (cell.w - w) / 2.0,
            Align::Right => cell.x + cell.w - w,
        };
        if x + w <= run.clip.x || x >= run.clip.x + run.clip.w {
            continue;
        }
        let sub = TextRun {
            faces: run.faces,
            stack: run.stack,
            x,
            y: line_top + ascent,
            text: cluster,
            font_size_pt: run.font_size_pt,
            color: run.color,
            align: Align::Left,
            clip: run.clip,
            bold: run.bold,
            italic: run.italic,
            underline: run.underline,
            double_underline: run.double_underline,
            strike: run.strike,
            highlight: run.highlight,
            dashed_underline: run.dashed_underline,
            rtl: false,
        };
        paint_text(pixmap, &sub);
    }
}

#[cfg(test)]
mod tests {
    use super::*;

    const SANS: &[u8] = include_bytes!("../../ooxml-text/tests/fonts/LiberationSans-Regular.ttf");
    const NASKH: &[u8] =
        include_bytes!("../../../packages/fonts/assets/NotoNaskhArabic-Regular.ttf");

    #[test]
    fn a_line_of_mixed_directions_is_painted_in_reading_order() {
        let mut stack = FontStack::default();
        let faces = [SANS, NASKH].map(|data| FontFace {
            data: data.into(),
            bold: false,
            italic: false,
            id: stack.store.register_slice(data).unwrap(),
            info: FaceInfo::read(data).unwrap(),
        });
        let clip = DlRect {
            x: 0.0,
            y: 0.0,
            w: 400.0,
            h: 40.0,
        };
        let paint = |parts: &[&str], rtl: bool| {
            let mut pixels = Pixmap::new(400, 40).unwrap();
            let mut x = 4.0;
            for part in parts {
                let run = TextRun {
                    faces: &faces,
                    stack: &stack,
                    x,
                    y: 28.0,
                    text: part,
                    font_size_pt: 18.0,
                    color: Color::BLACK,
                    align: Align::Left,
                    clip: &clip,
                    bold: false,
                    italic: false,
                    underline: false,
                    double_underline: false,
                    strike: false,
                    highlight: None,
                    dashed_underline: false,
                    rtl,
                };
                paint_text(&mut pixels, &run);
                x += measure_text_with_fonts(&faces, &stack, part, 18.0);
            }
            pixels
        };
        for (text, parts) in [
            ("Say שלום עולם now", &["Say ", "שלום עולם", " now"][..]),
            ("(שלום 12) first", &["(", "12", " ", "שלום", ") first"]),
            ("שלום Excel עולם", &["שלום", " Excel ", "עולם"]),
            ("שנת 2027 טובה", &["טובה", " ", "2027", " ", "שנת"]),
            (
                "Say שלום مرحبا now",
                &["Say ", "مرحبا", " ", "שלום", " now"],
            ),
            ("א1", &["1", "א"]),
        ] {
            assert!(paint(&[text], false) == paint(parts, false), "{text}");
        }
        for (text, parts) in [
            ("שלום Excel abc!", &["!", "Excel abc", " ", "שלום"][..]),
            ("(12) שלום", &["שלום", " ", "(12)"]),
            ("abc שלום.", &[".", "שלום", " ", "abc"]),
            ("abc 12!", &["!", "abc 12"]),
        ] {
            assert!(paint(&[text], true) == paint(parts, false), "{text}");
        }
    }
}
