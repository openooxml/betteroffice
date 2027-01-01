use ooxml_drawingml::GeometryPathCommand;

use crate::geom::{Path, PathSeg, Point, parse_color};

pub(crate) fn path_coord(value: f64) -> Result<f32, String> {
    let value = value as f32;
    value
        .is_finite()
        .then_some(value)
        .ok_or_else(|| "path contains a non-finite coordinate".to_string())
}

fn point(x: f64, y: f64) -> Result<Point, String> {
    Ok(Point::new(path_coord(x)?, path_coord(y)?))
}

pub(crate) fn build_path(commands: &[GeometryPathCommand]) -> Result<Path, String> {
    let mut segments = Vec::with_capacity(commands.len());
    for command in commands {
        segments.push(match *command {
            GeometryPathCommand::Move { x, y } => PathSeg::MoveTo(point(x, y)?),
            GeometryPathCommand::Line { x, y } => PathSeg::LineTo(point(x, y)?),
            GeometryPathCommand::Quad { cpx, cpy, x, y } => {
                PathSeg::QuadTo(point(cpx, cpy)?, point(x, y)?)
            }
            GeometryPathCommand::Cubic {
                cp1x,
                cp1y,
                cp2x,
                cp2y,
                x,
                y,
            } => PathSeg::CubicTo(point(cp1x, cp1y)?, point(cp2x, cp2y)?, point(x, y)?),
            GeometryPathCommand::Close => PathSeg::Close,
        });
    }
    if segments.is_empty() {
        return Err("path has no drawable commands".to_string());
    }
    Ok(Path(segments))
}

pub(crate) fn line_segments(
    (x1, y1, x2, y2): (f32, f32, f32, f32),
    width: f32,
    style: Option<&str>,
    rail: Option<f32>,
    device_pixels: bool,
    mut emit: impl FnMut(f32, f32, f32, f32, f32, Option<Vec<f32>>),
) {
    let snapped = || {
        if device_pixels {
            snap(x1, y1, x2, y2, width.round().max(1.0))
        } else {
            (x1, y1, x2, y2)
        }
    };
    match style {
        Some("double") => {
            let (x1, y1, x2, y2) = if rail.is_some() {
                snapped()
            } else {
                (x1, y1, x2, y2)
            };
            let (off, pen) = match rail {
                Some(rail) => ((width - rail) / 2.0, rail),
                None => ((width * 0.8).max(0.8), (width * 0.6).max(0.5)),
            };
            let horizontal = (y1 - y2).abs() <= (x1 - x2).abs();
            let (dx, dy) = if horizontal { (0.0, off) } else { (off, 0.0) };
            emit(x1 - dx, y1 - dy, x2 - dx, y2 - dy, pen, None);
            emit(x1 + dx, y1 + dy, x2 + dx, y2 + dy, pen, None);
        }
        Some(style) if !xlsx_render::border_dash(style).is_empty() => {
            let (x1, y1, x2, y2) = snapped();
            let pen = if device_pixels {
                width.round().max(1.0)
            } else {
                width
            };
            let scale = if style.starts_with("medium") {
                width / 2.0
            } else {
                width
            };
            let dash = xlsx_render::border_dash(style)
                .iter()
                .map(|run| run * scale)
                .collect();
            emit(x1, y1, x2, y2, pen, Some(dash));
        }
        _ => emit(x1, y1, x2, y2, width, None),
    }
}

fn snap(x1: f32, y1: f32, x2: f32, y2: f32, pen: f32) -> (f32, f32, f32, f32) {
    let offset = (pen as u32 % 2) as f32 / 2.0;
    if y1 == y2 {
        let y = y1.floor() + offset;
        (x1.round(), y, x2.round(), y)
    } else if x1 == x2 {
        let x = x1.floor() + offset;
        (x, y1.round(), x, y2.round())
    } else {
        (x1, y1, x2, y2)
    }
}

/// An 8x8 pattern tile as straight RGBA pixels, row-major.
pub(crate) fn pattern_tile(
    pattern: xlsx_render::PatternType,
    fg: &str,
    bg: &str,
) -> Result<Vec<u8>, String> {
    let bg = parse_color(bg)?.to_color_u8();
    let fg = parse_color(fg)?.to_color_u8();
    let mut tile = Vec::with_capacity(8 * 8 * 4);
    for (y, row) in pattern.mask().into_iter().enumerate() {
        let _ = y;
        for x in 0..8 {
            let c = if row & (1 << x) != 0 { fg } else { bg };
            tile.extend_from_slice(&[c.red(), c.green(), c.blue(), c.alpha()]);
        }
    }
    Ok(tile)
}
