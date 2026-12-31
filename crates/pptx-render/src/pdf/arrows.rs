use super::{
    FillRule, LineJoin, Op, PT, PathSeg, PdfAffine, PdfPaint, PdfPath, PdfStroke, Point, SlidePaint,
};
use crate::line_ends::{LineEnd, is_connector};

fn polygon(points: &[(f32, f32)], closed: bool) -> PdfPath {
    let mut path = Vec::with_capacity(points.len() + 1);
    for &(x, y) in points {
        let point = Point {
            x: x * PT,
            y: y * PT,
        };
        path.push(if path.is_empty() {
            PathSeg::MoveTo(point)
        } else {
            PathSeg::LineTo(point)
        });
    }
    if closed {
        path.push(PathSeg::Close);
    }
    PdfPath(path)
}

fn oval((x, y): (f32, f32), (rx, ry): (f32, f32), angle: f32) -> PdfPath {
    let (sin, cos) = angle.to_radians().sin_cos();
    let point = |u: f32, v: f32| Point {
        x: (x + cos * rx * u - sin * ry * v) * PT,
        y: (y + sin * rx * u + cos * ry * v) * PT,
    };
    let k = 0.552_284_8;
    PdfPath(vec![
        PathSeg::MoveTo(point(1.0, 0.0)),
        PathSeg::CubicTo(point(1.0, k), point(k, 1.0), point(0.0, 1.0)),
        PathSeg::CubicTo(point(-k, 1.0), point(-1.0, k), point(-1.0, 0.0)),
        PathSeg::CubicTo(point(-1.0, -k), point(-k, -1.0), point(0.0, -1.0)),
        PathSeg::CubicTo(point(k, -1.0), point(1.0, -k), point(1.0, 0.0)),
        PathSeg::Close,
    ])
}

impl SlidePaint<'_> {
    pub(super) fn line_ends(
        &mut self,
        ends: Vec<LineEnd>,
        width: f32,
        geometry: &str,
        paint: PdfPaint,
    ) {
        for end in ends {
            let path = match end {
                LineEnd::Arrow(points) => {
                    self.ops.push(Op::StrokePath {
                        path: polygon(&points, false),
                        stroke: PdfStroke {
                            width: width * PT,
                            cap: ooxml_pdf::LineCap::Butt,
                            join: LineJoin::Miter,
                            miter_limit: 10.0,
                            dash: None,
                        },
                        paint: paint.clone(),
                    });
                    continue;
                }
                LineEnd::Polygon(points) => polygon(&points, true),
                LineEnd::Oval {
                    center,
                    radii,
                    angle,
                } => {
                    if !is_connector(geometry) && !matches!(paint, PdfPaint::Solid(_)) {
                        let (sin, cos) = angle.to_radians().sin_cos();
                        let (rx, ry) = radii;
                        self.ops.push(Op::PushState);
                        self.ops.push(Op::Transform(PdfAffine([
                            cos * rx,
                            sin * rx,
                            -sin * ry,
                            cos * ry,
                            center.0 * PT,
                            center.1 * PT,
                        ])));
                        self.ops.push(Op::FillPath {
                            path: oval((0.0, 0.0), (1.0, 1.0), 0.0),
                            rule: FillRule::NonZero,
                            paint: paint.clone(),
                        });
                        self.ops.push(Op::PopState);
                        continue;
                    }
                    oval(center, radii, angle)
                }
            };
            self.ops.push(Op::FillPath {
                path,
                rule: FillRule::NonZero,
                paint: paint.clone(),
            });
        }
    }
}
