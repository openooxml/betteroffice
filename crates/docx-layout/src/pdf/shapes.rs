use ooxml_pdf::{
    GradientStop, LineCap, LineJoin, LinearGradient, Op, Paint, Path, PathSeg, Point,
    RadialGradient,
};
use serde_json::Value;

use super::PdfWarningKind;
use super::adapter::{Painter, Scope};
use super::geometry::{
    BoxPx, PT, clip, dash_array, ellipse, fill, number, paint, point, property, quad, rgba,
    shape_dash, stroke, transform, transformed_bounds, visual,
};
use super::pictures::cropped_rect;
use super::{PdfAdapterError as Error, Result};
use crate::display_list::{ShapePathCommand, ShapePrimitive};

impl Painter<'_, '_> {
    pub(super) fn shape(
        &mut self,
        shape: &ShapePrimitive,
        scope: Scope<'_>,
        opacity: f32,
    ) -> Result<Option<BoxPx>> {
        let bounds = BoxPx::signed(
            number(&shape.x)?,
            number(&shape.y)?,
            number(&shape.w)?,
            number(&shape.h)?,
        )?;
        let picture = shape
            .attrs
            .fill_paint
            .as_deref()
            .filter(|value| value.get("kind").and_then(Value::as_str) == Some("picture"));
        if shape.geometry_path.is_empty() && picture.is_some() {
            return Ok(None);
        }
        self.charge_paths(shape.geometry_path.len() as u64)?;
        let (path, endpoints) = shape_path(&shape.geometry_path)?;
        let placement = if let Some(value) = &shape.transform {
            let sx = if value.flip_h { -1.0 } else { 1.0 };
            let sy = if value.flip_v { -1.0 } else { 1.0 };
            let placement = visual(
                bounds,
                value.rotation.as_ref(),
                sx,
                sy,
                bounds.x + bounds.w / 2.0,
            )?;
            transform(&mut self.ops, placement);
            Some(placement)
        } else {
            None
        };
        for _ in &shape.attrs.effects {
            self.warn(PdfWarningKind::EffectDropped);
        }
        if let Some(picture) = picture {
            self.shape_picture(picture, &path, bounds, scope, opacity)?;
        } else if let Some(paint) = shape_fill(shape, bounds, opacity)? {
            self.ops.push(fill(path.clone(), paint));
        }
        if shape.stroke.is_some() || shape.attrs.stroke_paint.is_some() {
            self.shape_stroke(shape, path, endpoints, opacity)?;
        }
        placement.map_or_else(
            || bounds.normalized().map(Some),
            |placement| transformed_bounds(bounds, placement).map(Some),
        )
    }

    fn shape_picture(
        &mut self,
        value: &Value,
        path: &Path,
        bounds: BoxPx,
        scope: Scope<'_>,
        opacity: f32,
    ) -> Result<()> {
        let reference = value
            .get("pictureSrc")
            .or_else(|| value.get("pictureRelId"))
            .and_then(Value::as_str)
            .unwrap_or_default();
        let Some(image) = self.picture(reference, scope)? else {
            return self.placeholder(path.clone(), None, true, opacity);
        };
        if value.get("pictureFillMode").and_then(Value::as_str) == Some("tile") {
            self.warn(PdfWarningKind::EffectDropped);
        }
        let stretch = |key| {
            picture_fraction(value, "pictureStretchRect", key).map(|value| value.clamp(-10.0, 10.0))
        };
        let crop = |key| picture_fraction(value, "pictureSrcRect", key);
        let (left, top, right, bottom) = (
            stretch("left")?,
            stretch("top")?,
            stretch("right")?,
            stretch("bottom")?,
        );
        let (w, h) = (
            bounds.w * (1.0 - left - right),
            bounds.h * (1.0 - top - bottom),
        );
        if w <= 0.0 || h <= 0.0 {
            return Ok(());
        }
        let frame = BoxPx::new(bounds.x + left * bounds.w, bounds.y + top * bounds.h, w, h)?;
        if let Some(rect) = cropped_rect(
            frame,
            [crop("left")?, crop("top")?, crop("right")?, crop("bottom")?],
        )? {
            self.charge_paths(1)?;
            self.ops.push(Op::PushState);
            self.ops.push(clip(path.clone()));
            self.ops.push(clip(frame.path()));
            self.ops.push(Op::Image {
                image: image.id,
                rect: rect.rect(),
                opacity: opacity
                    * picture_property(value.get("pictureOpacity"), 1.0)?.clamp(0.0, 1.0),
                alt: None,
            });
            self.ops.push(Op::PopState);
        }
        Ok(())
    }

    fn shape_stroke(
        &mut self,
        shape: &ShapePrimitive,
        path: Path,
        endpoints: Option<[Point; 4]>,
        opacity: f32,
    ) -> Result<()> {
        let simple = shape.stroke.as_ref();
        let empty = Value::Null;
        let style = shape.attrs.stroke_paint.as_deref().unwrap_or(&empty);
        let field = |key| style.get(key).and_then(Value::as_str);
        let width = property(
            style,
            "width",
            simple
                .map(|stroke| number(&stroke.width))
                .transpose()?
                .unwrap_or(1.0),
        )?;
        if width < 0.0 {
            return Err(Error::Render("negative PDF shape stroke width".into()));
        }
        if width == 0.0 {
            return Ok(());
        }
        if field("compound").is_some_and(|kind| kind != "single")
            || field("alignment").is_some_and(|kind| kind != "center")
        {
            self.warn(PdfWarningKind::EffectDropped);
        }
        let paint = paint(
            field("color")
                .or_else(|| simple.map(|stroke| stroke.color.as_str()))
                .unwrap_or("#000000"),
            opacity,
        )?;
        let dash = if let Some(custom) = style.get("customDash") {
            Some(
                dash_array(custom)?
                    .into_iter()
                    .map(|value| value.max(0.0) * width)
                    .collect(),
            )
        } else {
            shape_dash(
                field("dash").or_else(|| simple.and_then(|stroke| stroke.dash.as_deref())),
                width,
            )?
        };
        let mut stroke = stroke(width, dash)?;
        stroke.cap = match field("cap") {
            None | Some("flat") => LineCap::Butt,
            Some("round") => LineCap::Round,
            Some("square") => LineCap::Square,
            Some(other) => {
                return Err(Error::Render(format!("unsupported PDF stroke cap {other}")));
            }
        };
        stroke.join = match field("join") {
            None | Some("miter") => LineJoin::Miter,
            Some("round") => LineJoin::Round,
            Some("bevel") => LineJoin::Bevel,
            Some(other) => {
                return Err(Error::Render(format!(
                    "unsupported PDF stroke join {other}"
                )));
            }
        };
        stroke.miter_limit = property(style, "miterLimit", 4.0)?.max(1.0);
        self.ops.push(Op::StrokePath {
            path,
            stroke: stroke.clone(),
            paint: paint.clone(),
        });
        stroke.dash = None;
        if let Some([start, next, previous, end]) = endpoints {
            for (key, tip, toward) in [("headEnd", start, next), ("tailEnd", end, previous)] {
                if let Some(value) = style.get(key)
                    && let Some((path, open)) = arrow(value, tip, toward, width)?
                {
                    self.charge_paths(1)?;
                    if open {
                        self.ops.push(Op::StrokePath {
                            path,
                            stroke: stroke.clone(),
                            paint: paint.clone(),
                        });
                    } else {
                        self.ops.push(fill(path, paint.clone()));
                    }
                }
            }
        }
        Ok(())
    }
}

fn picture_fraction(value: &Value, object: &str, key: &str) -> Result<f32> {
    picture_property(value.get(object).and_then(|object| object.get(key)), 0.0)
}

fn picture_property(value: Option<&Value>, default: f32) -> Result<f32> {
    value.and_then(Value::as_number).map_or(Ok(default), number)
}

fn shape_path(commands: &[ShapePathCommand]) -> Result<(Path, Option<[Point; 4]>)> {
    if !commands.iter().any(|command| {
        !matches!(
            command,
            ShapePathCommand::Move { .. } | ShapePathCommand::Close
        )
    }) {
        return Err(Error::Render("shape path has no drawable commands".into()));
    }
    let get = |x, y| -> Result<_> { Ok(point(number(x)?, number(y)?)) };
    let mut path = Vec::with_capacity(commands.len());
    let mut endpoints = Vec::new();
    let mut current = point(0.0, 0.0);
    let mut start = current;
    for command in commands {
        let segment = match command {
            ShapePathCommand::Move { x, y } => {
                current = get(x, y)?;
                start = current;
                PathSeg::MoveTo(current)
            }
            ShapePathCommand::Line { x, y } => {
                current = get(x, y)?;
                PathSeg::LineTo(current)
            }
            ShapePathCommand::Quad { cpx, cpy, x, y } => {
                let control = get(cpx, cpy)?;
                endpoints.push(control);
                let end = get(x, y)?;
                let segment = quad(current, control, end);
                current = end;
                segment
            }
            ShapePathCommand::Cubic {
                cp1x,
                cp1y,
                cp2x,
                cp2y,
                x,
                y,
            } => {
                let first = get(cp1x, cp1y)?;
                let second = get(cp2x, cp2y)?;
                endpoints.extend([first, second]);
                current = get(x, y)?;
                PathSeg::CubicTo(first, second, current)
            }
            ShapePathCommand::Close => {
                current = start;
                path.push(PathSeg::Close);
                continue;
            }
        };
        endpoints.push(current);
        path.push(segment);
    }
    endpoints.dedup();
    let count = endpoints.len();
    let endpoints = (count >= 2).then(|| {
        [
            endpoints[0],
            endpoints[1],
            endpoints[count - 2],
            endpoints[count - 1],
        ]
    });
    Ok((Path(path), endpoints))
}

fn arrow(value: &Value, tip: Point, toward: Point, width: f32) -> Result<Option<(Path, bool)>> {
    let kind = value.get("type").and_then(Value::as_str).unwrap_or("none");
    if kind == "none" {
        return Ok(None);
    }
    let factor = |key| match value.get(key).and_then(Value::as_str) {
        Some("sm") => 0.75,
        Some("lg") => 1.5,
        _ => 1.0,
    };
    let (sin, cos) = (toward.y - tip.y).atan2(toward.x - tip.x).sin_cos();
    let length = width * PT * 4.0 * factor("length");
    let half = width * PT * 2.0 * factor("width");
    if kind == "oval" {
        return Ok(Some((
            ellipse(BoxPx::new(
                (tip.x - half) / PT,
                (tip.y - half) / PT,
                half * 2.0 / PT,
                half * 2.0 / PT,
            )?),
            false,
        )));
    }
    let at = |forward: f32, across: f32| Point {
        x: tip.x + cos * forward - sin * across,
        y: tip.y + sin * forward + cos * across,
    };
    let mut path = vec![PathSeg::MoveTo(tip), PathSeg::LineTo(at(length, half))];
    if kind == "diamond" {
        path.push(PathSeg::LineTo(at(length * 2.0, 0.0)));
    }
    path.extend([PathSeg::LineTo(at(length, -half)), PathSeg::Close]);
    Ok(Some((Path(path), kind == "arrow")))
}

fn shape_fill(shape: &ShapePrimitive, bounds: BoxPx, opacity: f32) -> Result<Option<Paint>> {
    let empty = Value::Null;
    let value = shape.attrs.fill_paint.as_deref().unwrap_or(&empty);
    let color = value
        .get("color")
        .and_then(Value::as_str)
        .or(shape.fill.as_deref());
    match value.get("kind").and_then(Value::as_str).unwrap_or("solid") {
        "none" => Ok(None),
        "solid" | "theme" => color.map(|color| paint(color, opacity)).transpose(),
        "gradient" => gradient(value, bounds, color.unwrap_or("#000000"), opacity).map(Some),
        other => Err(Error::Render(format!("unsupported PDF shape fill {other}"))),
    }
}

fn gradient(value: &Value, bounds: BoxPx, fallback: &str, opacity: f32) -> Result<Paint> {
    let mut stops = Vec::new();
    if let Some(array) = value.get("stops") {
        let array = array
            .as_array()
            .ok_or_else(|| Error::Render("invalid PDF gradient stops".into()))?;
        for stop in array {
            let mut offset = property(stop, "position", 0.0)?;
            if offset > 1.0 {
                offset /= 100_000.0;
            }
            let color = stop
                .get("color")
                .and_then(Value::as_str)
                .unwrap_or(fallback);
            stops.push(GradientStop {
                offset: offset.clamp(0.0, 1.0),
                color: rgba(color, opacity)?,
            });
        }
    }
    if stops.len() < 2 {
        let color = match stops.first() {
            Some(stop) => stop.color,
            None => rgba(fallback, opacity)?,
        };
        stops = vec![
            GradientStop { offset: 0.0, color },
            GradientStop { offset: 1.0, color },
        ];
    }
    stops.sort_by(|a, b| a.offset.total_cmp(&b.offset));
    let (x, y) = (bounds.x + bounds.w / 2.0, bounds.y + bounds.h / 2.0);
    const MIN_GRADIENT_LENGTH_PX: f32 = 1.0 / 4096.0;
    match value
        .get("gradientType")
        .and_then(Value::as_str)
        .unwrap_or("linear")
    {
        "linear" => {
            let (dy, dx) = property(value, "angle", 0.0)?.to_radians().sin_cos();
            let reach = dx.abs() * bounds.w / 2.0 + dy.abs() * bounds.h / 2.0;
            let start = (x - dx * reach, y - dy * reach);
            let end = (x + dx * reach, y + dy * reach);
            let length = ((end.0 - start.0).powi(2) + (end.1 - start.1).powi(2)).sqrt();
            let start = point(start.0, start.1);
            let end = point(end.0, end.1);
            if !length.is_finite() || length <= MIN_GRADIENT_LENGTH_PX || start == end {
                return Err(Error::Render("invalid shape gradient".into()));
            }
            Ok(Paint::Linear(LinearGradient { start, end, stops }))
        }
        "radial" | "rectangular" | "path" => {
            let end_radius = bounds.w.max(bounds.h) / 2.0;
            if ![x, y, end_radius].into_iter().all(f32::is_finite)
                || end_radius <= MIN_GRADIENT_LENGTH_PX
            {
                return Err(Error::Render("invalid shape gradient".into()));
            }
            let center = point(x, y);
            Ok(Paint::Radial(RadialGradient {
                start: center,
                start_radius: 0.0,
                end: center,
                end_radius: end_radius * PT,
                stops,
            }))
        }
        other => Err(Error::Render(format!(
            "unsupported PDF gradient type {other}"
        ))),
    }
}
