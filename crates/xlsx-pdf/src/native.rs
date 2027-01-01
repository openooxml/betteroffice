use std::collections::HashMap;

use xlsx_render::{Align, DrawCmd, Rect as DlRect};

use crate::font::{self, PdfFonts};
use crate::geom::parse_color;

const WRAPPED_ASCENT_PER_PT: f32 = xlsx_render::geometry::PX_PER_PT as f32 * 0.7;
const WRAPPED_DESCENT_PER_PT: f32 = xlsx_render::geometry::PX_PER_PT as f32 * 0.2;

pub(crate) fn paint_label(
    pixmap: &mut impl font::TextTarget,
    fonts: &PdfFonts,
    cmd: &DrawCmd,
    w: u32,
    h: u32,
) -> Result<(), String> {
    let DrawCmd::Text {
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
        ghost: _,
        chart: _,
        rotation_deg,
        rotation_box,
        rotation_valign,
        stacked,
        wrap,
        runs,
    } = cmd
    else {
        return Ok(());
    };
    if !runs.is_empty()
        && let Some(pieces) = xlsx_render::run_pieces(cmd)
    {
        let mut measured = PieceWidths::new(piece_measure(fonts));
        let lines = match wrap {
            Some(wrap) => wrapped_lines(
                *y,
                *font_size,
                wrap,
                text,
                &pieces,
                &mut measured,
                clipped_to_target(*clip, w, h),
            ),
            None => vec![(*y, pieces)],
        };
        for (y, pieces) in lines {
            paint_pieces(
                pixmap,
                fonts,
                &mut measured,
                (*x, y),
                *align,
                clip,
                text,
                &pieces,
            )?;
        }
        return Ok(());
    }
    let run = font::TextRun {
        x: *x,
        y: *y,
        text,
        font_size_pt: *font_size,
        color: parse_color(color)?,
        align: *align,
        clip,
        bold: *bold,
        italic: *italic,
        underline: *underline,
        double_underline: double_underline(*underline_style),
        strike: *strike,
        highlight: highlight.as_deref().map(parse_color).transpose()?,
        dashed_underline: *dashed_underline,
        faces: fonts.chain(font_family.as_deref().unwrap_or("Calibri"), *bold, *italic),
        stack: &fonts.stack,
    };
    if *stacked {
        let cell = rotation_box.as_ref().unwrap_or(clip);
        font::paint_stacked_text(
            pixmap,
            &run,
            cell,
            (*rotation_valign).unwrap_or(xlsx_render::TextValign::Bottom),
        );
    } else if let Some(deg) = rotation_deg {
        let cell = rotation_box.as_ref().unwrap_or(clip);
        font::paint_rotated_text(
            pixmap,
            &run,
            *deg,
            cell,
            (*rotation_valign).unwrap_or(xlsx_render::TextValign::Bottom),
            number_format.as_ref(),
        );
    } else if let Some(layout) = number_format {
        let fits = xlsx_render::number_format::paint_number_format_with_limit(
            text,
            layout,
            *align,
            pixmap.numbers_use_padding().then_some((clip.x, clip.w)),
            pixmap.fill_limit(),
            |literal| font::measure_text_with_fonts(run.faces, run.stack, literal, *font_size),
            |literal, x| {
                font::paint_text(
                    pixmap,
                    &font::TextRun {
                        x,
                        text: literal,
                        align: Align::Left,
                        ..run
                    },
                )
            },
        );
        if !fits {
            pixmap.fill_limit_exceeded();
        }
    } else if let Some(wrap) = wrap {
        let lines = xlsx_render::wrap::wrap_lines(text, wrap.width, |line| {
            font::measure_text_with_fonts(run.faces, run.stack, line, *font_size)
        });
        let count = xlsx_render::wrap::wrapped_lines_kept(lines.len(), wrap);
        for (index, line) in lines.iter().take(count).enumerate() {
            font::paint_text(
                pixmap,
                &font::TextRun {
                    y: xlsx_render::wrap::wrapped_line_y(*y, index, count, wrap),
                    text: line,
                    ..run
                },
            );
        }
    } else {
        font::paint_text(pixmap, &run);
    }
    Ok(())
}

/// What part of a piece's text measures in the piece's faces.
fn piece_measure(fonts: &PdfFonts) -> impl FnMut(&xlsx_render::TextPiece, &str) -> f32 {
    move |piece: &xlsx_render::TextPiece, part: &str| {
        font::measure_text_with_fonts(
            piece_faces(fonts, piece),
            &fonts.stack,
            part,
            piece.font_size,
        )
    }
}

#[allow(clippy::too_many_arguments)]
fn paint_pieces(
    pixmap: &mut impl font::TextTarget,
    fonts: &PdfFonts,
    measured: &mut PieceWidths<impl FnMut(&xlsx_render::TextPiece, &str) -> f32>,
    (x, y): (f32, f32),
    align: Align,
    clip: &DlRect,
    text: &str,
    pieces: &[xlsx_render::TextPiece],
) -> Result<(), String> {
    let widths: Vec<f32> = pieces
        .iter()
        .map(|piece| measured.width(piece, &text[piece.range.clone()]))
        .collect();
    let mut pen = aligned_left(x, align, widths.iter().sum());
    for (piece, width) in pieces.iter().zip(widths) {
        font::paint_text(
            pixmap,
            &font::TextRun {
                faces: piece_faces(fonts, piece),
                stack: &fonts.stack,
                x: pen,
                y,
                text: &text[piece.range.clone()],
                font_size_pt: piece.font_size,
                color: parse_color(&piece.color)?,
                align: Align::Left,
                clip,
                bold: piece.bold,
                italic: piece.italic,
                underline: piece.underline,
                double_underline: double_underline(piece.underline_style),
                strike: piece.strike,
                highlight: None,
                dashed_underline: false,
            },
        );
        pen += width;
    }
    Ok(())
}

fn piece_faces<'f>(fonts: &'f PdfFonts, piece: &xlsx_render::TextPiece) -> &'f [font::FontFace] {
    let family = piece.font_family.as_deref().unwrap_or("Calibri");
    fonts.chain(family, piece.bold, piece.italic)
}

fn clipped_to_target(clip: DlRect, width: u32, height: u32) -> Option<DlRect> {
    let x = clip.x.max(0.0);
    let y = clip.y.max(0.0);
    let right = (clip.x + clip.w).min(width as f32);
    let bottom = (clip.y + clip.h).min(height as f32);
    (x.is_finite() && y.is_finite() && right > x && bottom > y).then_some(DlRect {
        x,
        y,
        w: right - x,
        h: bottom - y,
    })
}

/// once in its piece's face while the command's lines break and paint.
struct PieceWidths<M> {
    measure: M,
    widths: HashMap<PieceFace, HashMap<String, f32>>,
}

/// A piece's family, bold, italic and size bits.
type PieceFace = (Option<std::sync::Arc<str>>, bool, bool, u32);

impl<M: FnMut(&xlsx_render::TextPiece, &str) -> f32> PieceWidths<M> {
    fn new(measure: M) -> Self {
        Self {
            measure,
            widths: HashMap::new(),
        }
    }

    fn width(&mut self, piece: &xlsx_render::TextPiece, part: &str) -> f32 {
        let face = (
            piece.font_family.clone(),
            piece.bold,
            piece.italic,
            piece.font_size.to_bits(),
        );
        let widths = self.widths.entry(face).or_default();
        if let Some(&width) = widths.get(part) {
            return width;
        }
        let width = (self.measure)(piece, part);
        widths.insert(part.to_owned(), width);
        width
    }
}

/// The baseline and pieces of each line a wrapped command keeps.
fn wrapped_lines(
    y: f32,
    font_size: f32,
    wrap: &xlsx_render::TextWrap,
    text: &str,
    pieces: &[xlsx_render::TextPiece],
    measured: &mut PieceWidths<impl FnMut(&xlsx_render::TextPiece, &str) -> f32>,
    clip: Option<DlRect>,
) -> Vec<(f32, Vec<xlsx_render::TextPiece>)> {
    let mut lines = xlsx_render::wrap_run_lines(text, pieces, wrap.width, |piece, part| {
        measured.width(piece, part)
    });
    let count = xlsx_render::wrap::wrapped_lines_kept(lines.len(), wrap);
    lines.truncate(count);
    if let Some(first) = pieces.first()
        && pieces
            .iter()
            .any(|piece| piece.font_size != first.font_size)
        && let Some((block_top, metrics)) = wrapped_line_metrics(y, font_size, wrap, &lines)
    {
        let Some(clip) = clip else {
            return Vec::new();
        };
        let clip_bottom = clip.y + clip.h;
        let base_sized = metrics.iter().all(|(_, size)| *size == font_size);
        let mut visible = Vec::new();
        for (index, (line, (top, size))) in lines.into_iter().zip(metrics).enumerate() {
            let ascent = size * WRAPPED_ASCENT_PER_PT;
            let (baseline, line_top) = if base_sized {
                let baseline = xlsx_render::wrap::wrapped_line_y(y, index, count, wrap);
                (baseline, baseline - ascent)
            } else {
                (block_top + (top + ascent), block_top + top)
            };
            if line_top >= clip_bottom {
                break;
            }
            if baseline + size * WRAPPED_DESCENT_PER_PT > clip.y {
                visible.push((baseline, line));
            }
        }
        return visible;
    }

    lines
        .into_iter()
        .enumerate()
        .map(|(index, line)| {
            (
                xlsx_render::wrap::wrapped_line_y(y, index, count, wrap),
                line,
            )
        })
        .collect()
}

fn wrapped_line_metrics(
    y: f32,
    font_size: f32,
    wrap: &xlsx_render::TextWrap,
    lines: &[Vec<xlsx_render::TextPiece>],
) -> Option<(f32, Vec<(f32, f32)>)> {
    if !font_size.is_finite()
        || font_size <= 0.0
        || !wrap.line_height.is_finite()
        || wrap.line_height <= 0.0
    {
        return None;
    }

    let mut metrics = Vec::with_capacity(lines.len());
    let mut total_height = 0.0;
    for line in lines {
        if line.iter().any(|piece| piece.font_size.is_nan()) {
            return None;
        }
        let size = line
            .iter()
            .map(|piece| piece.font_size)
            .reduce(f32::max)
            .unwrap_or(font_size);
        let height = wrap.line_height * (size / font_size);
        if !height.is_finite() || height <= 0.0 {
            return None;
        }
        metrics.push((total_height, size));
        total_height += height;
    }
    let &(last_top, last_size) = metrics.last()?;
    let last_baseline = last_top + last_size * WRAPPED_ASCENT_PER_PT;
    let last_bottom = last_baseline + last_size * WRAPPED_DESCENT_PER_PT;
    if !total_height.is_finite() || !last_bottom.is_finite() {
        return None;
    }
    let top_anchor = y - font_size * WRAPPED_ASCENT_PER_PT;
    let bottom_anchor = y + font_size * WRAPPED_DESCENT_PER_PT - last_bottom;
    let block_top = match wrap.valign {
        xlsx_render::TextValign::Top => top_anchor,
        xlsx_render::TextValign::Center => top_anchor / 2.0 + bottom_anchor / 2.0,
        xlsx_render::TextValign::Bottom => bottom_anchor,
    };
    block_top.is_finite().then_some((block_top, metrics))
}

/// The left edge of a line `width` wide anchored at `x` by `align`.
fn aligned_left(x: f32, align: Align, width: f32) -> f32 {
    match align {
        Align::Left => x,
        Align::Center => x - width / 2.0,
        Align::Right => x - width,
    }
}

fn double_underline(style: Option<xlsx_render::RunUnderline>) -> bool {
    use xlsx_render::RunUnderline::{Double, DoubleAccounting};
    matches!(style, Some(Double | DoubleAccounting))
}
