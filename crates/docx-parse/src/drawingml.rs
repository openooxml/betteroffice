//! DOCX DrawingML parsing with direct-child lookup and integer-prefix parsing.

use std::collections::HashMap;

use crate::fmath;
use crate::scalars::ColorValue;
use crate::xml::{XmlElement, parse_javascript_integer_prefix};

pub use ooxml_drawingml::{
    GeometryPathCommand, GradientFill, GradientStop, LineEnd, PatternFill, Point2D, ShapeFill,
    ShapeOutline, Size2D, Transform2D, TransformResult, preset_geometry_to_path,
    resolve_color_value_to_hex,
};

const ANGLE_UNITS_PER_DEGREE: f64 = 60_000.0;
const MAX_CUSTOM_PATH_COMMANDS: usize = 2_048;
const MAX_CUSTOM_GUIDES: usize = 512;
const PRESET_GUIDE_SPACE: f64 = 100_000.0;
const MAX_ABS_CUSTOM_PATH_NUMBER: f64 = 1_000_000_000.0;
const MAX_ABS_NORMALIZED_PATH_NUMBER: f64 = 10_000.0;

pub fn parse_color_element(element: Option<&XmlElement>) -> Option<ColorValue> {
    let element = element?;
    ["a:srgbClr", "a:schemeClr", "a:sysClr", "a:prstClr"]
        .into_iter()
        .find_map(|name| element.child_by_full_name(name).and_then(parse_color))
}

/// One `a:srgbClr`, `a:schemeClr`, `a:sysClr` or `a:prstClr` element.
pub(crate) fn parse_color(color: &XmlElement) -> Option<ColorValue> {
    let base = match color.local_name() {
        "srgbClr" => ColorValue {
            rgb: Some(color.attribute(None, "val")?.to_owned()),
            ..ColorValue::default()
        },
        "schemeClr" => ColorValue {
            theme_color: Some(scheme_color(color.attribute(None, "val")?).to_owned()),
            ..ColorValue::default()
        },
        "sysClr" => ColorValue {
            rgb: Some(
                color
                    .attribute(None, "lastClr")
                    .unwrap_or("000000")
                    .to_owned(),
            ),
            ..ColorValue::default()
        },
        "prstClr" => ColorValue {
            rgb: Some(
                match color.attribute(None, "val")? {
                    "black" => "000000",
                    "white" => "FFFFFF",
                    "red" => "FF0000",
                    "green" => "00FF00",
                    "blue" => "0000FF",
                    "yellow" => "FFFF00",
                    "cyan" => "00FFFF",
                    "magenta" => "FF00FF",
                    _ => return None,
                }
                .to_owned(),
            ),
            ..ColorValue::default()
        },
        _ => return None,
    };
    Some(apply_color_modifiers(base, color))
}

fn apply_color_modifiers(mut color: ColorValue, element: &XmlElement) -> ColorValue {
    color.transforms = element
        .child_elements()
        .filter_map(|child| {
            ooxml_drawingml::ColorTransform::from_xml(
                child.local_name(),
                child.attribute(None, "val"),
            )
        })
        .collect();
    color
}

fn scheme_color(value: &str) -> &str {
    match value {
        "accent1" | "accent2" | "accent3" | "accent4" | "accent5" | "accent6" | "dk1" | "lt1"
        | "dk2" | "lt2" | "hlink" | "folHlink" | "phClr" => value,
        "tx1" => "text1",
        "tx2" => "text2",
        "bg1" => "background1",
        "bg2" => "background2",
        _ => "dk1",
    }
}

pub fn parse_fill(sp_pr: Option<&XmlElement>) -> Option<ShapeFill> {
    let sp_pr = sp_pr?;
    if sp_pr.child_by_full_name("a:noFill").is_some() {
        return Some(ShapeFill::named("none"));
    }
    if let Some(solid) = sp_pr.child_by_full_name("a:solidFill") {
        return Some(ShapeFill {
            fill_type: "solid".to_owned(),
            color: parse_color_element(Some(solid)),
            gradient: None,
            pattern: None,
        });
    }
    if sp_pr.child_by_full_name("a:gradFill").is_some() {
        return Some(ShapeFill::named("gradient"));
    }
    None
}

pub fn parse_outline(sp_pr: Option<&XmlElement>) -> Option<ShapeOutline> {
    let line = sp_pr?.child_by_full_name("a:ln")?;
    if line.child_by_full_name("a:noFill").is_some() {
        return None;
    }
    Some(ShapeOutline {
        width: numeric_attr(Some(line), "w"),
        color: line
            .child_by_full_name("a:solidFill")
            .and_then(|fill| parse_color_element(Some(fill))),
        style: line
            .child_by_full_name("a:prstDash")
            .and_then(|dash| dash.attribute(None, "val"))
            .map(str::to_owned),
        ..ShapeOutline::default()
    })
}

pub fn parse_gradient_fill(element: &XmlElement) -> ShapeFill {
    let mut gradient_type = "linear";
    let mut angle = None;
    if let Some(linear) = element.child_by_full_name("a:lin") {
        angle = numeric_attr(Some(linear), "ang").map(|value| value / 60_000.0);
    }
    if let Some(path) = element.child_by_full_name("a:path") {
        gradient_type = match path.attribute(None, "path") {
            Some("circle") => "radial",
            Some("rect") => "rectangular",
            _ => "path",
        };
    }
    let stops = element
        .child_by_full_name("a:gsLst")
        .into_iter()
        .flat_map(|list| list.children_by_local_name("gs"))
        .filter_map(|stop| {
            Some(GradientStop {
                position: numeric_attr(Some(stop), "pos").unwrap_or(0.0),
                color: parse_color_element(Some(stop))?,
            })
        })
        .collect();
    ShapeFill {
        fill_type: "gradient".to_owned(),
        color: None,
        gradient: Some(GradientFill {
            gradient_type: gradient_type.to_owned(),
            angle,
            stops,
        }),
        pattern: None,
    }
}

pub fn parse_line_end(element: &XmlElement) -> LineEnd {
    let end_type = match element.attribute(None, "type").unwrap_or("none") {
        value @ ("none" | "triangle" | "stealth" | "diamond" | "oval" | "arrow") => value,
        _ => "none",
    };
    LineEnd {
        end_type: end_type.to_owned(),
        width: element.attribute(None, "w").map(str::to_owned),
        length: element.attribute(None, "len").map(str::to_owned),
    }
}

pub fn rot_to_degrees(value: Option<&str>) -> Option<f64> {
    let value = value?;
    if value.is_empty() {
        return None;
    }
    parse_javascript_integer_prefix(value).map(|value| value / 60_000.0)
}

pub fn parse_transform(element: Option<&XmlElement>) -> TransformResult {
    let Some(element) = element else {
        return TransformResult {
            size: Size2D::default(),
            transform: None,
            offset: None,
        };
    };
    let extent = element.child_by_full_name("a:ext");
    let size = Size2D {
        width: numeric_attr(extent, "cx").unwrap_or(0.0),
        height: numeric_attr(extent, "cy").unwrap_or(0.0),
    };
    let offset = element.child_by_full_name("a:off").map(|offset| Point2D {
        x: numeric_attr(Some(offset), "x").unwrap_or(0.0),
        y: numeric_attr(Some(offset), "y").unwrap_or(0.0),
    });
    let rotation = rot_to_degrees(element.attribute(None, "rot"));
    let flip_h = (element.parse_boolean_attribute(None, "flipH") == Some(true)).then_some(true);
    let flip_v = (element.parse_boolean_attribute(None, "flipV") == Some(true)).then_some(true);
    let transform =
        (rotation.is_some() || flip_h.is_some() || flip_v.is_some()).then_some(Transform2D {
            rotation,
            flip_h,
            flip_v,
        });
    TransformResult {
        size,
        transform,
        offset,
    }
}

pub fn parse_shape_type(sp_pr: Option<&XmlElement>) -> String {
    sp_pr
        .and_then(|properties| properties.child_by_full_name("a:prstGeom"))
        .and_then(|preset| preset.attribute(None, "prst"))
        .unwrap_or("rect")
        .to_owned()
}

pub fn parse_preset_geometry_path(
    sp_pr: Option<&XmlElement>,
    aspect_ratio: f64,
) -> Option<Vec<GeometryPathCommand>> {
    let preset = sp_pr?.child_by_full_name("a:prstGeom")?;
    let shape_type = preset.attribute(None, "prst")?;
    let adjustments = preset_adjustments(preset);
    preset_outline(shape_type, &adjustments, aspect_ratio)
}

pub(crate) fn connector_path_for_rendering(sp_pr: &XmlElement) -> Option<Vec<GeometryPathCommand>> {
    let (shape_type, adjustments) = connector_guides(sp_pr)?;
    ooxml_drawingml::connector_geometry_for_rendering(&shape_type, &adjustments)
}

pub(crate) fn connector_guides(sp_pr: &XmlElement) -> Option<(String, HashMap<String, f64>)> {
    let preset = sp_pr.child_by_full_name("a:prstGeom")?;
    let shape_type = preset.attribute(None, "prst")?;
    if !ooxml_drawingml::is_corrected_connector_preset(shape_type)
        || parse_custom_geometry_path(sp_pr.child_by_full_name("a:custGeom")).is_some()
    {
        return None;
    }
    let mut adjustments = preset_adjustments(preset);
    adjustments.retain(|_, value| value.is_finite());
    Some((shape_type.to_owned(), adjustments))
}

fn preset_adjustments(preset: &XmlElement) -> HashMap<String, f64> {
    let mut values = standard_guide_values(PRESET_GUIDE_SPACE, PRESET_GUIDE_SPACE);
    apply_guide_list(Some(preset), "avLst", &mut values);
    let mut adjustments = HashMap::new();
    if let Some(list) = local_child(Some(preset), "avLst") {
        for guide in list.children_by_local_name("gd").take(MAX_CUSTOM_GUIDES) {
            if let Some(name) = guide.attribute(None, "name") {
                if let Some(value) = values.get(name) {
                    adjustments.insert(name.to_owned(), *value / PRESET_GUIDE_SPACE);
                }
            }
        }
    }
    adjustments
}

/// A preset's outline; a multi-path preset contributes its filled layers, or
/// every layer when none fills.
pub fn preset_outline(
    shape_type: &str,
    adjustments: &HashMap<String, f64>,
    aspect_ratio: f64,
) -> Option<Vec<GeometryPathCommand>> {
    if let Some(path) = preset_geometry_to_path(shape_type, adjustments, aspect_ratio) {
        return Some(path);
    }
    let layers = ooxml_drawingml::preset_geometry_layers(shape_type, adjustments, aspect_ratio)?;
    let filled = layers
        .iter()
        .any(|layer| layer.fill != ooxml_drawingml::PresetPathFill::None);
    let commands: Vec<_> = layers
        .into_iter()
        .filter(|layer| !filled || layer.fill != ooxml_drawingml::PresetPathFill::None)
        .flat_map(|layer| layer.commands)
        .collect();
    (!commands.is_empty()).then_some(commands)
}

pub fn parse_custom_geometry_path(
    custom_geometry: Option<&XmlElement>,
) -> Option<Vec<GeometryPathCommand>> {
    let path_list = local_child(custom_geometry, "pathLst")?;
    let mut result = Vec::new();
    for path in path_list.children_by_local_name("path") {
        if result.len() >= MAX_CUSTOM_PATH_COMMANDS {
            break;
        }
        let width = finite_path_attr(Some(path), "w").unwrap_or(1.0);
        let height = finite_path_attr(Some(path), "h").unwrap_or(1.0);
        let values = build_custom_guides(custom_geometry, width, height);
        result.extend(parse_custom_path(
            path,
            MAX_CUSTOM_PATH_COMMANDS - result.len(),
            &values,
        ));
    }
    (!result.is_empty()).then_some(result)
}

fn parse_custom_path(
    path: &XmlElement,
    remaining: usize,
    geometry_values: &HashMap<String, f64>,
) -> Vec<GeometryPathCommand> {
    let path_width = guide_path_attr(Some(path), "w", geometry_values);
    let path_height = guide_path_attr(Some(path), "h", geometry_values);
    let mut values = geometry_values.clone();
    if let Some(width) = path_width.filter(|value| *value > 0.0) {
        values.insert("w".into(), width);
        values.insert("r".into(), width);
        values.insert("hc".into(), width / 2.0);
    }
    if let Some(height) = path_height.filter(|value| *value > 0.0) {
        values.insert("h".into(), height);
        values.insert("b".into(), height);
        values.insert("vc".into(), height / 2.0);
    }

    let mut raw = Vec::new();
    let mut current = None;
    for child in path.child_elements() {
        if raw.len() >= remaining {
            break;
        }
        match child.local_name() {
            "moveTo" | "lnTo" => {
                let Some(point) = path_point(local_child(Some(child), "pt"), &values) else {
                    continue;
                };
                raw.push(if child.local_name() == "moveTo" {
                    GeometryPathCommand::Move {
                        x: point.0,
                        y: point.1,
                    }
                } else {
                    GeometryPathCommand::Line {
                        x: point.0,
                        y: point.1,
                    }
                });
                current = Some(point);
            }
            "quadBezTo" => {
                let points = path_points(child, &values);
                if points.len() >= 2 {
                    raw.push(GeometryPathCommand::Quad {
                        cpx: points[0].0,
                        cpy: points[0].1,
                        x: points[1].0,
                        y: points[1].1,
                    });
                    current = Some(points[1]);
                }
            }
            "cubicBezTo" => {
                let points = path_points(child, &values);
                if points.len() >= 3 {
                    raw.push(GeometryPathCommand::Cubic {
                        cp1x: points[0].0,
                        cp1y: points[0].1,
                        cp2x: points[1].0,
                        cp2y: points[1].1,
                        x: points[2].0,
                        y: points[2].1,
                    });
                    current = Some(points[2]);
                }
            }
            "arcTo" => {
                let Some(point) = current else { continue };
                let Some(wr) = guide_path_attr(Some(child), "wR", &values) else {
                    continue;
                };
                let Some(hr) = guide_path_attr(Some(child), "hR", &values) else {
                    continue;
                };
                let Some(start) = guide_path_attr(Some(child), "stAng", &values) else {
                    continue;
                };
                let Some(sweep) = guide_path_attr(Some(child), "swAng", &values) else {
                    continue;
                };
                let cubics = arc_to_cubics(point, wr, hr, start, sweep);
                for command in cubics.into_iter().take(remaining - raw.len()) {
                    if let GeometryPathCommand::Cubic { x, y, .. } = &command {
                        current = Some((*x, *y));
                    }
                    raw.push(command);
                }
            }
            "close" => raw.push(GeometryPathCommand::Close),
            _ => {}
        }
    }
    normalize_raw_path(raw, path_width, path_height)
}

fn arc_to_cubics(
    current: (f64, f64),
    width_radius: f64,
    height_radius: f64,
    start_angle: f64,
    sweep_angle: f64,
) -> Vec<GeometryPathCommand> {
    let rx = width_radius.abs();
    let ry = height_radius.abs();
    if rx <= 0.0 || ry <= 0.0 || sweep_angle == 0.0 {
        return Vec::new();
    }
    let start = angle_radians(start_angle);
    let sweep = angle_radians(sweep_angle);
    let center = (
        current.0 - rx * fmath::cos(start),
        current.1 - ry * fmath::sin(start),
    );
    let count = ((sweep.abs() / (std::f64::consts::PI / 2.0)).ceil() as usize).max(1);
    let segment_sweep = sweep / count as f64;
    let mut output = Vec::with_capacity(count);
    let mut p0 = current;
    for index in 0..count {
        let t0 = start + segment_sweep * index as f64;
        let t1 = t0 + segment_sweep;
        let alpha = 4.0 / 3.0 * fmath::tan(segment_sweep / 4.0);
        let p1 = (
            center.0 + rx * fmath::cos(t1),
            center.1 + ry * fmath::sin(t1),
        );
        let d0 = (-rx * fmath::sin(t0), ry * fmath::cos(t0));
        let d1 = (-rx * fmath::sin(t1), ry * fmath::cos(t1));
        output.push(GeometryPathCommand::Cubic {
            cp1x: p0.0 + alpha * d0.0,
            cp1y: p0.1 + alpha * d0.1,
            cp2x: p1.0 - alpha * d1.0,
            cp2y: p1.1 - alpha * d1.1,
            x: p1.0,
            y: p1.1,
        });
        p0 = p1;
    }
    output
}

fn normalize_raw_path(
    commands: Vec<GeometryPathCommand>,
    path_width: Option<f64>,
    path_height: Option<f64>,
) -> Vec<GeometryPathCommand> {
    let points = commands.iter().flat_map(command_points).collect::<Vec<_>>();
    let width = path_width
        .filter(|value| *value > 0.0)
        .unwrap_or_else(|| positive_extent(&points, true));
    let height = path_height
        .filter(|value| *value > 0.0)
        .unwrap_or_else(|| positive_extent(&points, false));
    commands
        .into_iter()
        .map(|command| normalize_command(command, width, height))
        .collect()
}

fn command_points(command: &GeometryPathCommand) -> Vec<(f64, f64)> {
    match command {
        GeometryPathCommand::Move { x, y } | GeometryPathCommand::Line { x, y } => vec![(*x, *y)],
        GeometryPathCommand::Quad { cpx, cpy, x, y } => vec![(*cpx, *cpy), (*x, *y)],
        GeometryPathCommand::Cubic {
            cp1x,
            cp1y,
            cp2x,
            cp2y,
            x,
            y,
        } => {
            vec![(*cp1x, *cp1y), (*cp2x, *cp2y), (*x, *y)]
        }
        GeometryPathCommand::Close => Vec::new(),
    }
}

fn positive_extent(points: &[(f64, f64)], x_axis: bool) -> f64 {
    let max = points.iter().fold(0.0_f64, |value, point| {
        value.max(if x_axis { point.0 } else { point.1 })
    });
    if max > 0.0 { max } else { 1.0 }
}

fn normalize_command(command: GeometryPathCommand, width: f64, height: f64) -> GeometryPathCommand {
    let x = |value| normalize_path_number(value, width);
    let y = |value| normalize_path_number(value, height);
    match command {
        GeometryPathCommand::Move { x: px, y: py } => {
            GeometryPathCommand::Move { x: x(px), y: y(py) }
        }
        GeometryPathCommand::Line { x: px, y: py } => {
            GeometryPathCommand::Line { x: x(px), y: y(py) }
        }
        GeometryPathCommand::Quad {
            cpx,
            cpy,
            x: px,
            y: py,
        } => GeometryPathCommand::Quad {
            cpx: x(cpx),
            cpy: y(cpy),
            x: x(px),
            y: y(py),
        },
        GeometryPathCommand::Cubic {
            cp1x,
            cp1y,
            cp2x,
            cp2y,
            x: px,
            y: py,
        } => GeometryPathCommand::Cubic {
            cp1x: x(cp1x),
            cp1y: y(cp1y),
            cp2x: x(cp2x),
            cp2y: y(cp2y),
            x: x(px),
            y: y(py),
        },
        GeometryPathCommand::Close => GeometryPathCommand::Close,
    }
}

fn normalize_path_number(value: f64, denominator: f64) -> f64 {
    let value = value / denominator;
    if value.is_finite() {
        value.clamp(
            -MAX_ABS_NORMALIZED_PATH_NUMBER,
            MAX_ABS_NORMALIZED_PATH_NUMBER,
        )
    } else {
        0.0
    }
}

fn build_custom_guides(
    geometry: Option<&XmlElement>,
    width: f64,
    height: f64,
) -> HashMap<String, f64> {
    let mut values = standard_guide_values(width, height);
    apply_guide_list(geometry, "avLst", &mut values);
    apply_guide_list(geometry, "gdLst", &mut values);
    values
}

fn standard_guide_values(width: f64, height: f64) -> HashMap<String, f64> {
    let width = if width > 0.0 { width } else { 1.0 };
    let height = if height > 0.0 { height } else { 1.0 };
    let short = width.min(height);
    let long = width.max(height);
    let mut values = HashMap::from([
        ("l".into(), 0.0),
        ("t".into(), 0.0),
        ("r".into(), width),
        ("b".into(), height),
        ("w".into(), width),
        ("h".into(), height),
        ("hc".into(), width / 2.0),
        ("vc".into(), height / 2.0),
        ("ss".into(), short),
        ("ls".into(), long),
        ("cd2".into(), 10_800_000.0),
        ("cd4".into(), 5_400_000.0),
        ("cd8".into(), 2_700_000.0),
        ("3cd4".into(), 16_200_000.0),
        ("3cd8".into(), 8_100_000.0),
        ("5cd8".into(), 13_500_000.0),
        ("7cd8".into(), 18_900_000.0),
    ]);
    for divisor in [2, 3, 4, 5, 6, 8, 10, 12, 16, 20, 32] {
        let divisor_f64 = divisor as f64;
        values.insert(format!("wd{divisor}"), width / divisor_f64);
        values.insert(format!("hd{divisor}"), height / divisor_f64);
        values.insert(format!("ssd{divisor}"), short / divisor_f64);
        values.insert(format!("lsd{divisor}"), long / divisor_f64);
    }
    values
}

fn apply_guide_list(
    parent: Option<&XmlElement>,
    list_name: &str,
    values: &mut HashMap<String, f64>,
) {
    let Some(list) = local_child(parent, list_name) else {
        return;
    };
    let mut pending = list
        .children_by_local_name("gd")
        .take(MAX_CUSTOM_GUIDES)
        .collect::<Vec<_>>();
    for _ in 0..pending.len() {
        if pending.is_empty() {
            break;
        }
        for index in (0..pending.len()).rev() {
            let guide = pending[index];
            let Some(name) = guide.attribute(None, "name") else {
                continue;
            };
            let Some(value) = evaluate_guide(guide.attribute(None, "fmla"), values) else {
                continue;
            };
            values.insert(name.to_owned(), value);
            pending.remove(index);
        }
    }
}

fn evaluate_guide(formula: Option<&str>, values: &HashMap<String, f64>) -> Option<f64> {
    let mut tokens = formula?.trim().split_whitespace();
    let operator = tokens.next()?;
    let args = tokens
        .map(|token| guide_token(token, values))
        .collect::<Option<Vec<_>>>()?;
    let x = args.first().copied().unwrap_or(0.0);
    let y = args.get(1).copied().unwrap_or(0.0);
    let z = args.get(2).copied().unwrap_or(0.0);
    let result = match operator {
        "val" => x,
        "*/" if z != 0.0 => x * y / z,
        "+-" => x + y - z,
        "+/" if z != 0.0 => (x + y) / z,
        "?:" => {
            if x > 0.0 {
                y
            } else {
                z
            }
        }
        "abs" => x.abs(),
        "at2" => fmath::atan2(y, x) * 180.0 * ANGLE_UNITS_PER_DEGREE / std::f64::consts::PI,
        "cat2" => x * fmath::cos(fmath::atan2(z, y)),
        "cos" => x * fmath::cos(angle_radians(y)),
        "max" => x.max(y),
        "min" => x.min(y),
        "mod" => (x * x + y * y + z * z).sqrt(),
        "pin" => y.max(x).min(z),
        "sat2" => x * fmath::sin(fmath::atan2(z, y)),
        "sin" => x * fmath::sin(angle_radians(y)),
        "sqrt" if x >= 0.0 => x.sqrt(),
        "tan" => x * fmath::tan(angle_radians(y)),
        _ => return None,
    };
    (result.is_finite() && result.abs() <= MAX_ABS_CUSTOM_PATH_NUMBER).then_some(result)
}

fn guide_token(token: &str, values: &HashMap<String, f64>) -> Option<f64> {
    finite_path_number(token).or_else(|| values.get(token).copied())
}

fn finite_path_number(value: &str) -> Option<f64> {
    let value = if value.trim().is_empty() {
        0.0
    } else {
        value.trim().parse::<f64>().ok()?
    };
    (value.is_finite() && value.abs() <= MAX_ABS_CUSTOM_PATH_NUMBER).then_some(value)
}

fn finite_path_attr(element: Option<&XmlElement>, name: &str) -> Option<f64> {
    finite_path_number(element?.attribute(None, name)?)
}

fn guide_path_attr(
    element: Option<&XmlElement>,
    name: &str,
    values: &HashMap<String, f64>,
) -> Option<f64> {
    guide_token(element?.attribute(None, name)?, values)
}

fn path_point(element: Option<&XmlElement>, values: &HashMap<String, f64>) -> Option<(f64, f64)> {
    Some((
        guide_path_attr(element, "x", values)?,
        guide_path_attr(element, "y", values)?,
    ))
}

fn path_points(command: &XmlElement, values: &HashMap<String, f64>) -> Vec<(f64, f64)> {
    command
        .children_by_local_name("pt")
        .filter_map(|point| path_point(Some(point), values))
        .collect()
}

fn angle_radians(value: f64) -> f64 {
    value / ANGLE_UNITS_PER_DEGREE * (std::f64::consts::PI / 180.0)
}

fn numeric_attr(element: Option<&XmlElement>, name: &str) -> Option<f64> {
    parse_javascript_integer_prefix(element?.attribute(None, name)?)
}
fn local_child<'a>(parent: Option<&'a XmlElement>, name: &str) -> Option<&'a XmlElement> {
    parent?
        .child_elements()
        .find(|child| child.local_name() == name)
}

#[cfg(test)]
mod tests {
    use super::*;
    use crate::xml::{ParseBudget, ParseLimits, parse_xml};

    fn root(xml: &str) -> XmlElement {
        let limits = ParseLimits::default();
        parse_xml(
            xml.as_bytes(),
            "drawing.xml",
            &mut ParseBudget::new(&limits),
        )
        .unwrap()
        .root()
        .unwrap()
        .clone()
    }

    #[test]
    fn color_transforms_preserve_order_signed_offsets_and_percentages() {
        use ooxml_drawingml::ColorTransform;

        let solid = root(
            r#"<a:solidFill><a:schemeClr val="accent1"><a:tint val="50%"/><a:lumMod val="50000"/><a:satOff val="-10%"/><a:hueOff val="-5400000"/><a:alphaMod val="50000"/><a:comp/></a:schemeClr></a:solidFill>"#,
        );
        let color = parse_color_element(Some(&solid)).unwrap();
        assert_eq!(
            color.transforms,
            vec![
                ColorTransform::Tint(0.5),
                ColorTransform::LumMod(0.5),
                ColorTransform::SatOff(-0.1),
                ColorTransform::HueOff(-0.25),
                ColorTransform::AlphaMod(0.5),
                ColorTransform::Comp,
            ]
        );
        for source in [
            r#"<a:srgbClr val="4472C4"><a:tint val="40000"/></a:srgbClr>"#,
            r#"<a:sysClr val="windowText" lastClr="4472C4"><a:tint val="40000"/></a:sysClr>"#,
            r#"<a:schemeClr val="accent1"><a:tint val="40000"/></a:schemeClr>"#,
        ] {
            let solid = root(&format!("<a:solidFill>{source}</a:solidFill>"));
            assert_eq!(
                resolve_color_value_to_hex(parse_color_element(Some(&solid)).as_ref()).as_deref(),
                Some("#CFD5EA")
            );
        }
        let solid = root(
            r#"<a:solidFill><a:prstClr val="black"><a:tint val="50000"/></a:prstClr></a:solidFill>"#,
        );
        assert_eq!(
            resolve_color_value_to_hex(parse_color_element(Some(&solid)).as_ref()).as_deref(),
            Some("#BCBCBC")
        );
    }

    #[test]
    fn colors_fills_outlines_and_null_line_ends_match_the_shared_package() {
        let solid = root(
            "<a:solidFill><a:schemeClr val=\"accent1\"><a:tint val=\"40000\"/></a:schemeClr></a:solidFill>",
        );
        assert_eq!(
            parse_color_element(Some(&solid)),
            Some(ColorValue {
                theme_color: Some("accent1".into()),
                transforms: vec![ooxml_drawingml::ColorTransform::Tint(0.4)],
                ..ColorValue::default()
            })
        );
        let properties = root(
            "<wps:spPr><a:gradFill/><a:ln w=\"19050px\"><a:solidFill><a:srgbClr val=\"00B0F0\"/></a:solidFill><a:prstDash val=\"dash\"/></a:ln></wps:spPr>",
        );
        assert_eq!(parse_fill(Some(&properties)).unwrap().fill_type, "gradient");
        assert_eq!(
            parse_outline(Some(&properties)).unwrap().width,
            Some(19_050.0)
        );
        let tail = parse_line_end(&root("<a:tailEnd type=\"oval\"/>"));
        assert_eq!(
            serde_json::to_value(tail).unwrap(),
            serde_json::json!({"type":"oval","width":null,"length":null})
        );
    }

    #[test]
    fn preset_adjust_values_use_normalized_guide_units() {
        for shape in ["chevron", "homePlate"] {
            for (guide, aspect, x) in [
                (75_000, 1.0, 0.25),
                (200_000, 4.0, 0.5),
                (600_000, 4.0, 0.0),
                (1, 1.0, 0.999_99),
            ] {
                let properties = root(&format!(
                    "<wps:spPr><a:prstGeom prst=\"{shape}\"><a:avLst><a:gd name=\"adj\" fmla=\"val {guide}\"/></a:avLst></a:prstGeom></wps:spPr>"
                ));
                assert_eq!(
                    parse_preset_geometry_path(Some(&properties), aspect).unwrap()[1],
                    GeometryPathCommand::Line { x, y: 0.0 },
                    "{shape}, adj={guide}, aspect={aspect}"
                );
            }
        }
    }

    #[test]
    fn preset_and_custom_geometry_are_bounded_and_normalized() {
        let properties =
            root("<wps:spPr><a:prstGeom prst=\"roundRect\"><a:avLst/></a:prstGeom></wps:spPr>");
        assert_eq!(
            parse_preset_geometry_path(Some(&properties), 1.0)
                .unwrap()
                .len(),
            10
        );
        let geometry = root(
            "<a:custGeom><a:gdLst><a:gd name=\"x1\" fmla=\"*/ w 1 2\"/></a:gdLst><a:pathLst><a:path w=\"100\" h=\"100\"><a:moveTo><a:pt x=\"0\" y=\"0\"/></a:moveTo><a:lnTo><a:pt x=\"x1\" y=\"100\"/></a:lnTo><a:close/></a:path></a:pathLst></a:custGeom>",
        );
        assert_eq!(
            parse_custom_geometry_path(Some(&geometry)).unwrap(),
            vec![
                GeometryPathCommand::Move { x: 0.0, y: 0.0 },
                GeometryPathCommand::Line { x: 0.5, y: 1.0 },
                GeometryPathCommand::Close
            ]
        );
        let hostile = root(
            "<a:custGeom><a:pathLst><a:path w=\"1\" h=\"1\"><a:moveTo><a:pt x=\"1e999\" y=\"0\"/></a:moveTo></a:path></a:pathLst></a:custGeom>",
        );
        assert_eq!(parse_custom_geometry_path(Some(&hostile)), None);
    }

    #[test]
    fn transforms_and_gradients_accept_integer_prefixes() {
        let transform = root(
            "<a:xfrm rot=\"2700000junk\" flipH=\"1\"><a:off x=\"10\" y=\"20\"/><a:ext cx=\"1828800\" cy=\"914400\"/></a:xfrm>",
        );
        let parsed = parse_transform(Some(&transform));
        assert_eq!(parsed.transform.unwrap().rotation, Some(45.0));
        assert_eq!(parsed.offset, Some(Point2D { x: 10.0, y: 20.0 }));
        let gradient = root(
            "<a:gradFill><a:gsLst><a:gs pos=\"0\"><a:srgbClr val=\"FF0000\"/></a:gs></a:gsLst><a:lin ang=\"5400000\"/></a:gradFill>",
        );
        assert_eq!(
            parse_gradient_fill(&gradient).gradient.unwrap().angle,
            Some(90.0)
        );
    }
}
