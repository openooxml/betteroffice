use ooxml_drawingml::GeometryPathCommand;

use crate::Stroke;

pub fn is_connector(geometry: &str) -> bool {
    matches!(
        geometry,
        "line"
            | "straightConnector1"
            | "bentConnector2"
            | "bentConnector3"
            | "bentConnector4"
            | "bentConnector5"
            | "curvedConnector2"
            | "curvedConnector3"
            | "curvedConnector4"
            | "curvedConnector5"
    )
}

fn path_points(commands: &[GeometryPathCommand], [x, y, w, h]: [f32; 4]) -> Vec<(f32, f32)> {
    let mut points: Vec<(f32, f32)> = Vec::new();
    let mut push = |px: f32, py: f32| {
        if points.last().is_none_or(|&(lx, ly)| lx != px || ly != py) {
            points.push((px, py));
        }
    };
    for command in commands {
        match *command {
            GeometryPathCommand::Close => continue,
            GeometryPathCommand::Move { x: cx, y: cy }
            | GeometryPathCommand::Line { x: cx, y: cy } => {
                push(x + cx as f32 * w, y + cy as f32 * h);
            }
            GeometryPathCommand::Quad {
                cpx,
                cpy,
                x: cx,
                y: cy,
            } => {
                push(x + cpx as f32 * w, y + cpy as f32 * h);
                push(x + cx as f32 * w, y + cy as f32 * h);
            }
            GeometryPathCommand::Cubic {
                cp1x,
                cp1y,
                cp2x,
                cp2y,
                x: cx,
                y: cy,
            } => {
                push(x + cp1x as f32 * w, y + cp1y as f32 * h);
                push(x + cp2x as f32 * w, y + cp2y as f32 * h);
                push(x + cx as f32 * w, y + cy as f32 * h);
            }
        }
    }
    points
}

pub enum LineEnd {
    Polygon(Vec<(f32, f32)>),
    Arrow([(f32, f32); 3]),
    Oval {
        center: (f32, f32),
        radii: (f32, f32),
        angle: f32,
    },
}

pub fn line_ends(
    commands: &[GeometryPathCommand],
    stroke: &Stroke,
    bounds: [f32; 4],
) -> Vec<LineEnd> {
    if (stroke.head_end.is_none() && stroke.tail_end.is_none())
        || !stroke.width.is_finite()
        || stroke.width <= 0.0
    {
        return Vec::new();
    }
    let points = path_points(commands, bounds);
    if points.len() < 2 {
        return Vec::new();
    }
    let mut result = Vec::new();
    let ends = [
        (stroke.head_end.as_ref(), points[1], points[0]),
        (
            stroke.tail_end.as_ref(),
            points[points.len() - 2],
            points[points.len() - 1],
        ),
    ];
    for (end, from, tip) in ends {
        let Some(end) = end else { continue };
        if !end.width.is_finite()
            || !end.length.is_finite()
            || end.width <= 0.0
            || end.length <= 0.0
        {
            continue;
        }
        let dx = tip.0 - from.0;
        let dy = tip.1 - from.1;
        let distance = dx.hypot(dy);
        if !distance.is_finite() || distance < 1e-6 {
            continue;
        }
        let (ux, uy) = (dx / distance, dy / distance);
        let (tx, ty) = tip;
        let half = end.width / 2.0;
        let (nx, ny) = (-uy * half, ux * half);
        let (bx, by) = (tx - ux * end.length, ty - uy * end.length);
        let left = (bx + nx, by + ny);
        let right = (bx - nx, by - ny);
        result.push(match end.kind.as_str() {
            "triangle" => LineEnd::Polygon(vec![tip, left, right]),
            "stealth" => LineEnd::Polygon(vec![
                tip,
                left,
                (tx - ux * end.length * 0.6, ty - uy * end.length * 0.6),
                right,
            ]),
            "arrow" => LineEnd::Arrow([left, tip, right]),
            "diamond" => {
                let (ax, ay) = (ux * end.length / 2.0, uy * end.length / 2.0);
                LineEnd::Polygon(vec![
                    (tx + ax, ty + ay),
                    (tx + nx, ty + ny),
                    (tx - ax, ty - ay),
                    (tx - nx, ty - ny),
                ])
            }
            "oval" => LineEnd::Oval {
                center: tip,
                radii: (end.length / 2.0, half),
                angle: uy.atan2(ux).to_degrees(),
            },
            _ => continue,
        });
    }
    result
}
