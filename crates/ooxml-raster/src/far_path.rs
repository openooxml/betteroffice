//! Drawing for paths that reach further than tiny-skia's integers do.
//!
//! tiny-skia clips edges in floating point but keeps a path's bounds in `i32`:
//! past 2^29 px the supersampled rows wrap, and past 2^31 the width saturates,
//! which drops the path or panics. Nearer paths go to tiny-skia as they are.

use std::borrow::Cow;

use tiny_skia::{
    FillRule, Mask, Paint, Path, PathBuilder, PathSegment, PathStroker, PixmapMut, Point, Stroke,
    Transform,
};

/// Device coordinates from here on are brought in: half of where rows wrap.
const FAR: f64 = 268_435_456.0;

/// Far points move onto a box of this half size, well outside any canvas. An
/// `f32` resolves an eighth of a pixel there.
const EDGE: f64 = 1_048_576.0;

/// Past this an `f64` cannot place an edge on the canvas to a fraction of a
/// pixel, and nothing is drawn.
const UNPLACEABLE: f64 = 1_125_899_906_842_624.0;

/// Halvings of one curve: enough to bring `UNPLACEABLE` down to `EDGE`.
const MAX_CURVE_SPLITS: u32 = 48;

type Place = (f64, f64);

/// `PixmapMut::fill_path` for a path of any size.
#[doc(hidden)]
pub fn fill_path(
    pixmap: &mut PixmapMut<'_>,
    path: &Path,
    paint: &Paint<'_>,
    rule: FillRule,
    transform: Transform,
    mask: Option<&Mask>,
) {
    match fill_geometry(path, transform) {
        Some((Cow::Owned(path), placed)) => {
            let mut paint = paint.clone();
            paint.shader.transform(transform);
            pixmap.fill_path(&path, &paint, rule, placed, mask);
        }
        Some((Cow::Borrowed(path), _)) => pixmap.fill_path(path, paint, rule, transform, mask),
        None => {}
    }
}

/// `PixmapMut::stroke_path`, filling a solid stroke's outline through
/// [`fill_path`]. Hairlines and dashes stay with tiny-skia.
#[doc(hidden)]
pub fn stroke_path(
    pixmap: &mut PixmapMut<'_>,
    path: &Path,
    paint: &Paint<'_>,
    stroke: &Stroke,
    transform: Transform,
    mask: Option<&Mask>,
) {
    let is_solid = stroke.dash.is_none() && !is_hairline(stroke.width, transform);
    if !is_solid {
        pixmap.stroke_path(path, paint, stroke, transform, mask);
        return;
    }
    let resolution = PathStroker::compute_resolution_scale(&transform);
    if let Some(outline) = path.stroke(stroke, resolution) {
        fill_path(pixmap, &outline, paint, FillRule::Winding, transform, mask);
    }
}

/// tiny-skia's own test, to the bit: it outlines every other stroke itself.
fn is_hairline(width: f32, transform: Transform) -> bool {
    let mut sides = [Point::from_xy(width, 0.0), Point::from_xy(0.0, width)];
    Transform {
        tx: 0.0,
        ty: 0.0,
        ..transform
    }
    .map_points(&mut sides);
    sides.iter().all(|side| {
        let (x, y) = (side.x.abs(), side.y.abs());
        x.max(y) + x.min(y) * 0.5 <= 1.0
    })
}

/// The path and transform to fill for `path` under `transform`: the same ones,
/// or for a far path its device-space equivalent. `None` fills nothing.
#[doc(hidden)]
pub fn fill_geometry(path: &Path, transform: Transform) -> Option<(Cow<'_, Path>, Transform)> {
    if !is_far(path, transform) {
        return Some((Cow::Borrowed(path), transform));
    }
    let is_placeable = path.points().iter().all(|point| {
        let (x, y) = place(transform, point.x, point.y);
        x.abs() <= UNPLACEABLE && y.abs() <= UNPLACEABLE
    });
    if !is_placeable {
        return None;
    }
    let place = |point: Point| place(transform, point.x, point.y);
    let mut fill = FarFill::default();
    for segment in path.segments() {
        match segment {
            PathSegment::MoveTo(to) => fill.move_to(place(to)),
            PathSegment::LineTo(to) => fill.line_to(place(to)),
            PathSegment::QuadTo(control, to) => {
                fill.curve_to([fill.current, place(control), place(to)], MAX_CURVE_SPLITS);
            }
            PathSegment::CubicTo(control1, control2, to) => {
                let curve = [fill.current, place(control1), place(control2), place(to)];
                fill.curve_to(curve, MAX_CURVE_SPLITS);
            }
            PathSegment::Close => fill.close(),
        }
    }
    fill.close();
    let path = fill.builder.finish()?;
    Some((Cow::Owned(path), Transform::identity()))
}

fn is_far(path: &Path, transform: Transform) -> bool {
    let bounds = path.bounds();
    [bounds.left(), bounds.right()].into_iter().any(|x| {
        [bounds.top(), bounds.bottom()].into_iter().any(|y| {
            let (x, y) = place(transform, x, y);
            x.abs() >= FAR || y.abs() >= FAR
        })
    })
}

fn place(transform: Transform, x: f32, y: f32) -> Place {
    let (x, y) = (f64::from(x), f64::from(y));
    let axis = |across: f32, down: f32, offset: f32| {
        f64::from(across) * x + f64::from(down) * y + f64::from(offset)
    };
    (
        axis(transform.sx, transform.kx, transform.tx),
        axis(transform.ky, transform.sy, transform.ty),
    )
}

/// Moves what lies outside the box onto its edge, after splitting each segment
/// where it crosses. The part inside keeps its shape, and no point inside sees
/// its winding change. Subpaths close in full, as a fill closes them.
#[derive(Default)]
struct FarFill {
    builder: PathBuilder,
    start: Place,
    current: Place,
    drawn: (f32, f32),
    is_open: bool,
}

impl FarFill {
    fn move_to(&mut self, to: Place) {
        self.close();
        self.drawn = on_box(to);
        self.start = to;
        self.current = to;
    }

    fn line_to(&mut self, to: Place) {
        let from = self.current;
        let mut crossings = Vec::new();
        for edge in [-EDGE, EDGE] {
            if (from.0 < edge) != (to.0 < edge) {
                let at = (edge - from.0) / (to.0 - from.0);
                crossings.push((at, (edge, lerp(from.1, to.1, at))));
            }
            if (from.1 < edge) != (to.1 < edge) {
                let at = (edge - from.1) / (to.1 - from.1);
                crossings.push((at, (lerp(from.0, to.0, at), edge)));
            }
        }
        crossings.sort_by(|left, right| left.0.total_cmp(&right.0));
        for (_, crossing) in crossings {
            self.draw_line(crossing);
        }
        self.draw_line(to);
        self.current = to;
    }

    fn draw_line(&mut self, to: Place) {
        let to = on_box(to);
        if to != self.drawn {
            self.open();
            self.builder.line_to(to.0, to.1);
            self.drawn = to;
        }
    }

    /// Starts the subpath once it has something to draw.
    fn open(&mut self) {
        if !self.is_open {
            self.builder.move_to(self.drawn.0, self.drawn.1);
            self.is_open = true;
        }
    }

    fn curve_to<const N: usize>(&mut self, curve: [Place; N], splits: u32) {
        let end = curve[N - 1];
        if curve
            .iter()
            .all(|(x, y)| x.abs() <= EDGE && y.abs() <= EDGE)
        {
            self.open();
            match curve.map(on_box).as_slice() {
                [_, (cx, cy), (x, y)] => self.builder.quad_to(*cx, *cy, *x, *y),
                [_, (ax, ay), (bx, by), (x, y)] => {
                    self.builder.cubic_to(*ax, *ay, *bx, *by, *x, *y);
                }
                _ => unreachable!("a curve has one or two control points"),
            }
            self.drawn = on_box(end);
            self.current = end;
            return;
        }
        let beyond_one_edge = curve.iter().all(|point| point.0 <= -EDGE)
            || curve.iter().all(|point| point.0 >= EDGE)
            || curve.iter().all(|point| point.1 <= -EDGE)
            || curve.iter().all(|point| point.1 >= EDGE);
        if beyond_one_edge || splits == 0 {
            self.line_to(end);
            return;
        }
        let (first, second) = halves(curve);
        self.curve_to(first, splits - 1);
        self.curve_to(second, splits - 1);
    }

    fn close(&mut self) {
        self.line_to(self.start);
        if self.is_open {
            self.builder.close();
            self.is_open = false;
        }
    }
}

/// De Casteljau at the middle of the curve.
fn halves<const N: usize>(curve: [Place; N]) -> ([Place; N], [Place; N]) {
    let (mut points, mut first, mut second) = (curve, curve, curve);
    for (step, point) in first.iter_mut().enumerate() {
        let last = N - 1 - step;
        *point = points[0];
        second[last] = points[last];
        for index in 0..last {
            let (from, to) = (points[index], points[index + 1]);
            points[index] = (lerp(from.0, to.0, 0.5), lerp(from.1, to.1, 0.5));
        }
    }
    (first, second)
}

fn on_box((x, y): Place) -> (f32, f32) {
    (x.clamp(-EDGE, EDGE) as f32, y.clamp(-EDGE, EDGE) as f32)
}

fn lerp(from: f64, to: f64, at: f64) -> f64 {
    from + (to - from) * at
}
