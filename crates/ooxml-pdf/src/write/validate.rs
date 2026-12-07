use crate::page::{Document, Op, Paint, Path, PathSeg, Point, Rect, Stroke, TextMode};

use super::PdfError;

/// Validates the entire model, including skipped content, before writing.
pub(super) fn document(doc: &Document) -> Result<(), PdfError> {
    for font in &doc.fonts {
        finite(font.coords.iter().map(|&(_, coordinate)| coordinate))?;
    }
    for page in &doc.pages {
        if ![page.width, page.height]
            .into_iter()
            .all(|value| value > 0.0 && value <= 14_400.0)
        {
            return Err(PdfError::InvalidDocument(
                "page dimensions must be in (0, 14400] points".into(),
            ));
        }
        ops(&page.ops, doc)?;
    }
    Ok(())
}

fn ops(operations: &[Op], doc: &Document) -> Result<(), PdfError> {
    let mut depth = 0usize;
    for op in operations {
        match op {
            Op::PushState => depth += 1,
            Op::PopState => {
                depth = depth.checked_sub(1).ok_or_else(|| {
                    PdfError::InvalidDocument("PopState without PushState in this scope".into())
                })?;
            }
            Op::Transform(transform) => finite(transform.0)?,
            Op::Clip { path, .. } => validate_path(path)?,
            Op::FillPath { path, paint, .. } => {
                validate_path(path)?;
                validate_paint(paint)?;
            }
            Op::StrokePath {
                path,
                stroke,
                paint,
            } => {
                validate_path(path)?;
                validate_stroke(stroke)?;
                validate_paint(paint)?;
            }
            Op::Image {
                image,
                rect,
                opacity,
                ..
            } => {
                if image.0 as usize >= doc.images.len() {
                    return Err(PdfError::InvalidDocument(format!(
                        "image index {} is out of range",
                        image.0
                    )));
                }
                validate_rect(*rect)?;
                finite([*opacity])?;
            }
            Op::GlyphRun(run) => {
                if run.font.0 as usize >= doc.fonts.len() {
                    return Err(PdfError::InvalidDocument(format!(
                        "font index {} is out of range",
                        run.font.0
                    )));
                }
                finite([run.size])?;
                point(run.origin)?;
                for glyph in &run.glyphs {
                    finite([glyph.x, glyph.y, glyph.advance])?;
                }
                validate_paint(&run.paint)?;
                if let TextMode::Stroke(stroke) | TextMode::FillStroke(stroke) = &run.mode {
                    validate_stroke(stroke)?;
                }
            }
            Op::Group {
                opacity,
                ops: children,
            } => {
                finite([*opacity])?;
                ops(children, doc)?;
            }
            Op::Link { rects, .. } => {
                for &rect in rects {
                    validate_rect(rect)?;
                }
            }
            Op::Dest {
                point: destination, ..
            } => point(*destination)?,
        }
    }
    Ok(())
}

fn finite(values: impl IntoIterator<Item = f32>) -> Result<(), PdfError> {
    if values.into_iter().all(f32::is_finite) {
        Ok(())
    } else {
        Err(PdfError::InvalidDocument("non-finite number".into()))
    }
}

fn point(point: Point) -> Result<(), PdfError> {
    finite([point.x, point.y])
}

fn validate_rect(rect: Rect) -> Result<(), PdfError> {
    finite([rect.x, rect.y, rect.width, rect.height])
}

fn validate_path(path: &Path) -> Result<(), PdfError> {
    for segment in &path.0 {
        match *segment {
            PathSeg::MoveTo(p) | PathSeg::LineTo(p) => point(p)?,
            PathSeg::CubicTo(first, second, end) => {
                point(first)?;
                point(second)?;
                point(end)?;
            }
            PathSeg::Close => {}
        }
    }
    Ok(())
}

fn validate_paint(paint: &Paint) -> Result<(), PdfError> {
    let stops = match paint {
        Paint::Solid(_) => return Ok(()),
        Paint::Linear(gradient) => {
            point(gradient.start)?;
            point(gradient.end)?;
            &gradient.stops
        }
        Paint::Radial(gradient) => {
            point(gradient.start)?;
            point(gradient.end)?;
            finite([gradient.start_radius, gradient.end_radius])?;
            &gradient.stops
        }
    };
    finite(stops.iter().map(|stop| stop.offset))
}

fn validate_stroke(stroke: &Stroke) -> Result<(), PdfError> {
    finite([stroke.width, stroke.miter_limit])?;
    if let Some(dash) = &stroke.dash {
        finite(dash.array.iter().copied())?;
        finite([dash.offset])?;
    }
    Ok(())
}
