use ooxml_pdf::{
    Affine, Color, Dash, FillRule, LineCap, LineJoin, Op, Paint, Path, PathSeg, Point, Rect, Stroke,
};
use serde_json::{Number, Value};

use super::{PdfAdapterError as Error, Result};

pub(super) const PT: f32 = 72.0 / 96.0;

pub(super) fn finite(value: f32) -> Result<f32> {
    if value.is_finite() {
        Ok(value)
    } else {
        Err(Error::Render("non-finite PDF coordinate".into()))
    }
}

pub(super) fn number(value: &Number) -> Result<f32> {
    finite(value.as_f64().unwrap_or(f64::NAN) as f32)
}

pub(super) fn optional(value: Option<&Number>, default: f32) -> Result<f32> {
    value
        .map(number)
        .transpose()
        .map(|value| value.unwrap_or(default))
}

pub(super) fn property(object: &Value, key: &str, default: f32) -> Result<f32> {
    match object.get(key) {
        Some(Value::Number(value)) => number(value),
        Some(_) => Err(Error::Render(format!(
            "invalid numeric PDF paint property {key}"
        ))),
        None => Ok(default),
    }
}

#[derive(Clone, Copy)]
pub(super) struct BoxPx {
    pub x: f32,
    pub y: f32,
    pub w: f32,
    pub h: f32,
}

impl BoxPx {
    pub(super) fn read(x: &Number, y: &Number, w: &Number, h: &Number) -> Result<Self> {
        Self::new(number(x)?, number(y)?, number(w)?, number(h)?)
    }

    pub(super) fn new(x: f32, y: f32, w: f32, h: f32) -> Result<Self> {
        if w < 0.0 || h < 0.0 {
            return Err(Error::Render("negative PDF rectangle dimensions".into()));
        }
        Self::signed(x, y, w, h)
    }

    pub(super) fn signed(x: f32, y: f32, w: f32, h: f32) -> Result<Self> {
        finite(x + w)?;
        finite(y + h)?;
        Ok(Self { x, y, w, h })
    }

    pub(super) fn normalized(self) -> Result<Self> {
        let x = self.x.min(self.x + self.w);
        let y = self.y.min(self.y + self.h);
        Self::new(x, y, self.w.abs(), self.h.abs())
    }

    pub(super) fn rect(self) -> Rect {
        Rect {
            x: self.x * PT,
            y: self.y * PT,
            width: self.w * PT,
            height: self.h * PT,
        }
    }

    pub(super) fn path(self) -> Path {
        let (x, y, r, b) = (self.x, self.y, self.x + self.w, self.y + self.h);
        Path(vec![
            PathSeg::MoveTo(point(x, y)),
            PathSeg::LineTo(point(r, y)),
            PathSeg::LineTo(point(r, b)),
            PathSeg::LineTo(point(x, b)),
            PathSeg::Close,
        ])
    }

    pub(super) fn intersect(self, other: Self) -> Self {
        let x = self.x.max(other.x);
        let y = self.y.max(other.y);
        let right = (self.x + self.w).min(other.x + other.w);
        let bottom = (self.y + self.h).min(other.y + other.h);
        Self {
            x,
            y,
            w: (right - x).max(0.0),
            h: (bottom - y).max(0.0),
        }
    }
}

pub(super) fn point(x: f32, y: f32) -> Point {
    Point {
        x: x * PT,
        y: y * PT,
    }
}

pub(super) fn line(a: (f32, f32), b: (f32, f32)) -> Path {
    Path(vec![
        PathSeg::MoveTo(point(a.0, a.1)),
        PathSeg::LineTo(point(b.0, b.1)),
    ])
}

pub(super) fn quad(start: Point, control: Point, end: Point) -> PathSeg {
    let towards = |p: Point| Point {
        x: p.x / 3.0 + control.x * (2.0 / 3.0),
        y: p.y / 3.0 + control.y * (2.0 / 3.0),
    };
    PathSeg::CubicTo(towards(start), towards(end), end)
}

pub(super) fn ellipse(frame: BoxPx) -> Path {
    let (rx, ry) = (frame.w / 2.0, frame.h / 2.0);
    let (x, y) = (frame.x + rx, frame.y + ry);
    let (kx, ky) = (rx * 0.552_284_8, ry * 0.552_284_8);
    Path(vec![
        PathSeg::MoveTo(point(x + rx, y)),
        PathSeg::CubicTo(
            point(x + rx, y + ky),
            point(x + kx, y + ry),
            point(x, y + ry),
        ),
        PathSeg::CubicTo(
            point(x - kx, y + ry),
            point(x - rx, y + ky),
            point(x - rx, y),
        ),
        PathSeg::CubicTo(
            point(x - rx, y - ky),
            point(x - kx, y - ry),
            point(x, y - ry),
        ),
        PathSeg::CubicTo(
            point(x + kx, y - ry),
            point(x + rx, y - ky),
            point(x + rx, y),
        ),
        PathSeg::Close,
    ])
}

pub(super) fn fill(path: Path, paint: Paint) -> Op {
    Op::FillPath {
        path,
        rule: FillRule::NonZero,
        paint,
    }
}

pub(super) fn clip(path: Path) -> Op {
    Op::Clip {
        path,
        rule: FillRule::NonZero,
    }
}

pub(super) fn stroke(width: f32, dash: Option<Vec<f32>>) -> Result<Stroke> {
    finite(width)?;
    let dash = dash
        .map(|array| {
            if array.len() < 2
                || !array.len().is_multiple_of(2)
                || array.iter().any(|&value| value < 0.0 || !value.is_finite())
                || finite(array.iter().sum())? <= 0.0
            {
                return Err(Error::Render("invalid PDF dash pattern".into()));
            }
            Ok(Dash {
                array: array.into_iter().map(|value| value * PT).collect(),
                offset: 0.0,
            })
        })
        .transpose()?;
    Ok(Stroke {
        width: width * PT,
        cap: LineCap::Butt,
        join: LineJoin::Miter,
        miter_limit: 4.0,
        dash,
    })
}

pub(super) fn dash_array(value: &Value) -> Result<Vec<f32>> {
    value
        .as_array()
        .ok_or_else(|| Error::Render("invalid PDF dash array".into()))?
        .iter()
        .map(|value| {
            value
                .as_number()
                .ok_or_else(|| Error::Render("invalid PDF dash length".into()))
                .and_then(number)
        })
        .collect()
}

pub(super) fn shape_dash(name: Option<&str>, width: f32) -> Result<Option<Vec<f32>>> {
    let gap = (width * 2.0).max(2.0);
    let dash = (width * 3.0).max(2.0);
    let array = match name.unwrap_or_default() {
        "" | "solid" => return Ok(None),
        "dot" | "dotted" | "sysDot" => vec![width.max(1.0), gap],
        "dash" | "dashed" | "dashSmallGap" | "sysDash" => vec![dash, gap],
        "lgDash" | "dashLong" | "dashLongHeavy" => vec![(width * 6.0).max(4.0), gap],
        "dashDot" | "lgDashDot" | "sysDashDot" | "dashDotHeavy" => vec![dash, gap, width, gap],
        "dashDotDot" | "lgDashDotDot" | "sysDashDotDot" | "dashDotDotHeavy" => {
            vec![dash, gap, width, gap, width, gap]
        }
        other => return Err(Error::Render(format!("unsupported PDF dash style {other}"))),
    };
    Ok(Some(array))
}

pub(super) fn visual(
    bounds: BoxPx,
    angle: Option<&Number>,
    sx: f32,
    sy: f32,
    scale_x_origin: f32,
) -> Result<Affine> {
    let (x, y) = (bounds.x + bounds.w / 2.0, bounds.y + bounds.h / 2.0);
    let (sin, cos) = optional(angle, 0.0)?.to_radians().sin_cos();
    let values = [
        cos * sx,
        sin * sx,
        -sin * sy,
        cos * sy,
        (x + cos * ((1.0 - sx) * scale_x_origin - x) + sin * sy * y) * PT,
        (y + sin * ((1.0 - sx) * scale_x_origin - x) - cos * sy * y) * PT,
    ];
    for value in values {
        finite(value)?;
    }
    Ok(Affine(values))
}

pub(super) fn transform(ops: &mut Vec<Op>, value: Affine) {
    if value != Affine([1.0, 0.0, 0.0, 1.0, 0.0, 0.0]) {
        ops.push(Op::Transform(value));
    }
}

pub(super) fn transformed_bounds(
    bounds: BoxPx,
    Affine([a, b, c, d, e, f]): Affine,
) -> Result<BoxPx> {
    let (x, y, r, bottom) = (bounds.x, bounds.y, bounds.x + bounds.w, bounds.y + bounds.h);
    let corners = [(x, y), (r, y), (r, bottom), (x, bottom)];
    let (mut left, mut top, mut right, mut lower) = (
        f32::INFINITY,
        f32::INFINITY,
        f32::NEG_INFINITY,
        f32::NEG_INFINITY,
    );
    for (x, y) in corners {
        let x_pt = finite(a * x + c * y + e / PT)?;
        let y_pt = finite(b * x + d * y + f / PT)?;
        left = left.min(x_pt);
        top = top.min(y_pt);
        right = right.max(x_pt);
        lower = lower.max(y_pt);
    }
    BoxPx::new(left, top, right - left, lower - top)
}

pub(super) fn paint(value: &str, opacity: f32) -> Result<Paint> {
    rgba(value, opacity).map(Paint::Solid)
}

pub(super) fn rgba(value: &str, opacity: f32) -> Result<Color> {
    let mut color = color(value).ok_or_else(|| Error::Render(format!("bad color: {value}")))?;
    color.a = (f32::from(color.a) * opacity).round() as u8;
    Ok(color)
}

fn color(value: &str) -> Option<Color> {
    let named = [
        ("black", "#000000"),
        ("silver", "#c0c0c0"),
        ("gray", "#808080"),
        ("white", "#ffffff"),
        ("maroon", "#800000"),
        ("red", "#ff0000"),
        ("purple", "#800080"),
        ("fuchsia", "#ff00ff"),
        ("green", "#008000"),
        ("lime", "#00ff00"),
        ("olive", "#808000"),
        ("yellow", "#ffff00"),
        ("navy", "#000080"),
        ("blue", "#0000ff"),
        ("teal", "#008080"),
        ("aqua", "#00ffff"),
    ];
    let value = named
        .iter()
        .find(|(name, _)| name.eq_ignore_ascii_case(value.trim()))
        .map_or(value, |(_, hex)| *hex);
    if value.eq_ignore_ascii_case("transparent") {
        return Some(Color {
            r: 0,
            g: 0,
            b: 0,
            a: 0,
        });
    }
    if let Some(hex) = value.strip_prefix('#') {
        let width = match hex.len() {
            3 | 4 => 1,
            6 | 8 => 2,
            _ => return None,
        };
        let byte = |index: usize| {
            let digit =
                u8::from_str_radix(hex.get(index * width..(index + 1) * width)?, 16).ok()?;
            Some(if width == 1 { digit * 17 } else { digit })
        };
        return Some(Color {
            r: byte(0)?,
            g: byte(1)?,
            b: byte(2)?,
            a: if hex.len() == 4 * width {
                byte(3)?
            } else {
                255
            },
        });
    }
    let (body, alpha) = value
        .strip_prefix("rgb(")
        .map(|body| (body, false))
        .or_else(|| value.strip_prefix("rgba(").map(|body| (body, true)))?;
    let mut values = body.strip_suffix(')')?.split(',').map(str::trim);
    let component = |value: &str, max: f32| -> Option<u8> {
        let scaled = if let Some(percent) = value.strip_suffix('%') {
            percent.parse::<f32>().ok()?.clamp(0.0, 100.0) * 2.55
        } else {
            let raw = value.parse::<f32>().ok()?.clamp(0.0, max);
            if max == 1.0 { raw * 255.0 } else { raw }
        };
        Some(scaled.round() as u8)
    };
    let r = component(values.next()?, 255.0)?;
    let g = component(values.next()?, 255.0)?;
    let b = component(values.next()?, 255.0)?;
    let a = if alpha {
        component(values.next()?, 1.0)?
    } else {
        255
    };
    values.next().is_none().then_some(Color { r, g, b, a })
}


