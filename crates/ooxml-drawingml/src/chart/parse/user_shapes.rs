//! The `c:userShapes` part (ISO/IEC 29500-1 21.3): shapes a chart lays over
//! itself, anchored as fractions of the chart frame.

use super::{
    ChartXml, MAX_DEEP_DEPTH, child, children, first_deep, parse_fill, parse_index, parse_line,
    parse_number, run_properties,
};
use crate::GeometryPathCommand;
use crate::chart::model::{
    ChartFill, ChartLine, ChartManualLayout, ChartShapeParagraph, ChartShapeRun, ChartShapeText,
    ChartTextProperties, ChartUserShape, ChartUserShapeAnchor,
};

const MAX_USER_SHAPES: usize = 1_024;
/// The size of an equation that sets none.
const DEFAULT_SIZE_PT: f64 = 11.0;
/// Runs, breaks and paragraphs one shape's text may hold.
const MAX_SHAPE_RUNS: usize = 4_096;
/// Characters, line breaks included, one shape's text may hold, so laying
/// it out stays small whatever the part holds; the rest is dropped.
const MAX_SHAPE_TEXT_CHARS: usize = 8_192;
/// `a:bodyPr` left, top, right and bottom insets when it sets none, in EMU.
const DEFAULT_INSETS_EMU: [f64; 4] = [91_440.0, 45_720.0, 91_440.0, 45_720.0];

/// The shapes a `c:userShapes` root draws, in paint order. Pictures and
/// graphic frames are skipped.
pub fn parse_chart_user_shapes<E: ChartXml>(root: &E) -> Vec<ChartUserShape> {
    let mut shapes = Vec::new();
    for element in root.child_elements() {
        let Some(anchor) = parse_anchor(element) else {
            continue;
        };
        for content in element.child_elements() {
            collect(content, anchor, None, 0, &mut shapes);
        }
    }
    shapes
}

/// The shapes a worksheet drawing's anchor holds, each filling the anchor's
/// box or, inside a group, its part of it.
pub fn parse_anchored_shapes<E: ChartXml>(anchor: &E) -> Vec<ChartUserShape> {
    let frame = ChartUserShapeAnchor::Relative {
        x: 0.0,
        y: 0.0,
        to_x: 1.0,
        to_y: 1.0,
    };
    let mut shapes = Vec::new();
    for content in anchor.child_elements() {
        collect(content, frame, None, 0, &mut shapes);
    }
    shapes
}

/// The text of one shape.
pub fn parse_shape_label<E: ChartXml>(shape: &E) -> Option<ChartShapeText> {
    child(shape, "txBody")
        .map(|body| parse_text_body(body, style_color(child(shape, "style"), "fontRef")))
}

fn is_hidden<E: ChartXml>(shape: &E) -> bool {
    ["nvSpPr", "nvCxnSpPr", "nvGrpSpPr"]
        .iter()
        .find_map(|properties| child(child(shape, properties)?, "cNvPr"))
        .and_then(|properties| properties.attribute(None, "hidden"))
        .is_some_and(|hidden| matches!(hidden, "1" | "true"))
}

/// The branch of an `mc:AlternateContent` this parser reads: Office 2010's
/// drawing extensions, else the fallback. The fallback of a graphic frame, such
/// as a slicer's, is a note for older versions of Excel, which is not drawn.
fn alternate<E: ChartXml>(element: &E) -> Option<&E> {
    children(element, "Choice")
        .find(|choice| choice.attribute(None, "Requires") == Some("a14"))
        .or_else(|| {
            let framed = children(element, "Choice")
                .any(|choice| first_deep(choice, "graphicFrame", 0).is_some());
            child(element, "Fallback").filter(|_| !framed)
        })
}

fn parse_anchor<E: ChartXml>(element: &E) -> Option<ChartUserShapeAnchor> {
    let from = child(element, "from")?;
    let (x, y) = (marker(from, "x")?, marker(from, "y")?);
    match element.local_name() {
        "relSizeAnchor" => {
            let to = child(element, "to")?;
            Some(ChartUserShapeAnchor::Relative {
                x,
                y,
                to_x: marker(to, "x")?,
                to_y: marker(to, "y")?,
            })
        }
        "absSizeAnchor" => {
            let ext = child(element, "ext")?;
            Some(ChartUserShapeAnchor::Absolute {
                x,
                y,
                cx_emu: parse_number(ext.attribute(None, "cx"))?,
                cy_emu: parse_number(ext.attribute(None, "cy"))?,
            })
        }
        _ => None,
    }
}

fn marker<E: ChartXml>(parent: &E, local: &str) -> Option<f64> {
    parse_number(Some(&child(parent, local)?.descendant_text()))
}

fn collect<E: ChartXml>(
    element: &E,
    anchor: ChartUserShapeAnchor,
    bounds: Option<ChartManualLayout>,
    depth: usize,
    shapes: &mut Vec<ChartUserShape>,
) {
    if shapes.len() >= MAX_USER_SHAPES || is_hidden(element) {
        return;
    }
    match element.local_name() {
        "sp" | "cxnSp" => shapes.push(parse_shape(element, anchor, bounds)),
        "AlternateContent" if depth < MAX_DEEP_DEPTH => {
            for content in alternate(element).into_iter().flat_map(E::child_elements) {
                collect(content, anchor, bounds, depth + 1, shapes);
            }
        }
        "grpSp" if depth < MAX_DEEP_DEPTH => {
            let Some(group) = transform(element, "grpSpPr") else {
                return;
            };
            let members = element.child_elements().flat_map(|member| {
                let (own, chosen) = match member.local_name() {
                    "AlternateContent" => (None, alternate(member)),
                    _ => (Some(member), None),
                };
                own.into_iter()
                    .chain(chosen.into_iter().flat_map(E::child_elements))
            });
            for member in members {
                let placement = transform(member, "spPr")
                    .or_else(|| transform(member, "grpSpPr"))
                    .and_then(|own| own.off.zip(own.ext));
                let placed = match placement {
                    Some((off, ext)) => match group_child_bounds(&group, off, ext, bounds) {
                        Some(placed) => Some(placed),
                        None => continue,
                    },
                    None => bounds,
                };
                collect(member, anchor, placed, depth + 1, shapes);
            }
        }
        _ => {}
    }
}

/// An `a:xfrm`: offset and extent, plus a group's child offset and extent.
struct Transform {
    off: Option<(f64, f64)>,
    ext: Option<(f64, f64)>,
    child_off: Option<(f64, f64)>,
    child_ext: Option<(f64, f64)>,
}

fn transform<E: ChartXml>(element: &E, properties: &str) -> Option<Transform> {
    let xfrm = child(child(element, properties)?, "xfrm")?;
    let pair = |local: &str, first: &str, second: &str| {
        let point = child(xfrm, local)?;
        Some((
            parse_number(point.attribute(None, first))?,
            parse_number(point.attribute(None, second))?,
        ))
    };
    let transform = Transform {
        off: pair("off", "x", "y"),
        ext: pair("ext", "cx", "cy"),
        child_off: pair("chOff", "x", "y"),
        child_ext: pair("chExt", "cx", "cy"),
    };
    (transform.off.zip(transform.ext).is_some()
        || (properties == "grpSpPr" && transform.child_off.zip(transform.child_ext).is_some()))
    .then_some(transform)
}

/// Where `member` sits in the anchor's box: its offset and extent in the
/// group's child space, mapped onto the box the group itself fills.
fn group_child_bounds(
    group: &Transform,
    (x, y): (f64, f64),
    (w, h): (f64, f64),
    outer: Option<ChartManualLayout>,
) -> Option<ChartManualLayout> {
    let (child_x, child_y) = group.child_off.or(group.off)?;
    let (child_w, child_h) = group.child_ext.or(group.ext)?;
    if child_w <= 0.0 || child_h <= 0.0 {
        return None;
    }
    let outer = outer.unwrap_or(ChartManualLayout {
        x: 0.0,
        y: 0.0,
        w: 1.0,
        h: 1.0,
    });
    let placed = ChartManualLayout {
        x: outer.x + (x - child_x) / child_w * outer.w,
        y: outer.y + (y - child_y) / child_h * outer.h,
        w: w / child_w * outer.w,
        h: h / child_h * outer.h,
    };
    [placed.x, placed.y, placed.w, placed.h]
        .iter()
        .all(|value| value.is_finite())
        .then_some(placed)
}

fn parse_shape<E: ChartXml>(
    shape: &E,
    anchor: ChartUserShapeAnchor,
    bounds: Option<ChartManualLayout>,
) -> ChartUserShape {
    let properties = child(shape, "spPr");
    let style = child(shape, "style");
    let mut line = parse_line(properties);
    if let Some(color) = style_color(style, "lnRef") {
        let line = line.get_or_insert_with(ChartLine::default);
        line.color.get_or_insert(color);
    }
    let preset = properties.and_then(|properties| child(properties, "prstGeom"));
    let xfrm = properties.and_then(|properties| child(properties, "xfrm"));
    let set = |name: &str| {
        xfrm.and_then(|xfrm| xfrm.attribute(None, name))
            .is_some_and(|value| matches!(value, "1" | "true"))
    };
    let custom = properties.and_then(|properties| child(properties, "custGeom"));
    let path = custom.map_or(Some(Vec::new()), custom_path);
    let readable = path.is_some();
    let outline = properties.and_then(|properties| child(properties, "ln"));
    let arrow = |end: &str| {
        outline
            .and_then(|outline| child(outline, end)?.attribute(None, "type"))
            .is_some_and(|kind| kind != "none")
    };
    ChartUserShape {
        anchor,
        bounds,
        adjustments: preset
            .and_then(|preset| child(preset, "avLst"))
            .into_iter()
            .flat_map(|list| children(list, "gd"))
            .filter_map(|guide| {
                let value = guide.attribute(None, "fmla")?.strip_prefix("val ")?;
                Some((
                    guide.attribute(None, "name")?.to_owned(),
                    parse_number(Some(value))? / 100_000.0,
                ))
            })
            .collect(),
        path: path.unwrap_or_default(),
        rotation_deg: xfrm
            .and_then(|xfrm| parse_number(xfrm.attribute(None, "rot")))
            .map_or(0.0, |rotation| (rotation / 60_000.0).rem_euclid(360.0)),
        flip_h: set("flipH"),
        flip_v: set("flipV"),
        arrows: [arrow("headEnd"), arrow("tailEnd")],
        geometry: preset
            .and_then(|geometry| geometry.attribute(None, "prst"))
            .map(str::to_owned),
        // A body whose outline cannot be read is left out, not drawn as a rectangle.
        fill: parse_fill(properties)
            .or_else(|| style_color(style, "fillRef").map(|color| ChartFill::Solid { color }))
            .filter(|_| readable && custom.is_none_or(fills_a_path)),
        line: line.filter(|_| readable),
        text: parse_shape_label(shape),
    }
}

/// Whether any path of an `a:custGeom` is filled.
fn fills_a_path<E: ChartXml>(geometry: &E) -> bool {
    child(geometry, "pathLst").is_some_and(|list| {
        children(list, "path").any(|path| path.attribute(None, "fill") != Some("none"))
    })
}

/// An `a:custGeom`'s paths, joined, in fractions of the shape's box. `None`
/// when a point names a guide or a command has no straight or Bezier form.
fn custom_path<E: ChartXml>(geometry: &E) -> Option<Vec<GeometryPathCommand>> {
    const MAX_COMMANDS: usize = 10_000;
    let mut commands = Vec::new();
    for path in children(child(geometry, "pathLst")?, "path") {
        let size = |name: &str| parse_number(path.attribute(None, name)).filter(|size| *size > 0.0);
        let (w, h) = (size("w")?, size("h")?);
        for command in path.child_elements() {
            let points = children(command, "pt")
                .map(|point| {
                    Some((
                        parse_number(point.attribute(None, "x"))? / w,
                        parse_number(point.attribute(None, "y"))? / h,
                    ))
                })
                .collect::<Option<Vec<_>>>()?;
            commands.push(match (command.local_name(), points.as_slice()) {
                ("moveTo", &[(x, y)]) => GeometryPathCommand::Move { x, y },
                ("lnTo", &[(x, y)]) => GeometryPathCommand::Line { x, y },
                ("quadBezTo", &[(cpx, cpy), (x, y)]) => {
                    GeometryPathCommand::Quad { cpx, cpy, x, y }
                }
                ("cubicBezTo", &[(cp1x, cp1y), (cp2x, cp2y), (x, y)]) => {
                    GeometryPathCommand::Cubic {
                        cp1x,
                        cp1y,
                        cp2x,
                        cp2y,
                        x,
                        y,
                    }
                }
                ("close", []) => GeometryPathCommand::Close,
                _ => return None,
            });
            if commands.len() > MAX_COMMANDS {
                return None;
            }
        }
    }
    Some(commands)
}

/// The colour a `cdr:style` reference paints with. Background fill styles need
/// a theme fill list.
fn style_color<E: ChartXml>(style: Option<&E>, local: &str) -> Option<String> {
    let reference = child(style?, local)?;
    if parse_index(reference.attribute(None, "idx"))
        .is_some_and(|index| index == 0.0 || (local == "fillRef" && index >= 1000.0))
    {
        return None;
    }
    reference.solid_fill_hex()
}

fn parse_text_body<E: ChartXml>(body: &E, font_color: Option<String>) -> ChartShapeText {
    let properties = child(body, "bodyPr");
    let inset = |index: usize, name: &str| {
        properties
            .and_then(|properties| parse_number(properties.attribute(None, name)))
            .filter(|inset| *inset >= 0.0)
            .unwrap_or(DEFAULT_INSETS_EMU[index])
    };
    let base = ChartTextProperties {
        color: font_color,
        ..ChartTextProperties::default()
    };
    let list = child(body, "lstStyle");
    let mut budget = MAX_SHAPE_RUNS;
    let mut chars = MAX_SHAPE_TEXT_CHARS;
    ChartShapeText {
        paragraphs: children(body, "p")
            .map_while(|paragraph| {
                budget = budget.checked_sub(1)?;
                Some(parse_paragraph(
                    paragraph,
                    list,
                    &base,
                    &mut budget,
                    &mut chars,
                ))
            })
            .collect(),
        anchor: properties
            .and_then(|properties| properties.attribute(None, "anchor"))
            .map(str::to_owned),
        insets_emu: [
            inset(0, "lIns"),
            inset(1, "tIns"),
            inset(2, "rIns"),
            inset(3, "bIns"),
        ],
        wrap: properties.and_then(|properties| properties.attribute(None, "wrap")) != Some("none"),
        upright: properties
            .and_then(|properties| properties.attribute(None, "upright"))
            .is_some_and(|upright| matches!(upright, "1" | "true")),
    }
}

fn parse_paragraph<E: ChartXml>(
    paragraph: &E,
    list: Option<&E>,
    base: &ChartTextProperties,
    budget: &mut usize,
    chars: &mut usize,
) -> ChartShapeParagraph {
    const LEVELS: [&str; 9] = [
        "lvl1pPr", "lvl2pPr", "lvl3pPr", "lvl4pPr", "lvl5pPr", "lvl6pPr", "lvl7pPr", "lvl8pPr",
        "lvl9pPr",
    ];
    let properties = child(paragraph, "pPr");
    let level = properties
        .and_then(|properties| properties.attribute(None, "lvl"))
        .and_then(|level| level.trim().parse::<usize>().ok())
        .unwrap_or(0);
    let defaults = list.and_then(|list| child(list, "defPPr"));
    let level_properties = list.and_then(|list| child(list, LEVELS.get(level)?));
    let mut style = base.clone();
    let mut align = None;
    for scope in [defaults, level_properties, properties]
        .into_iter()
        .flatten()
    {
        align = scope.attribute(None, "algn").or(align);
        if let Some(run) = child(scope, "defRPr") {
            style = shape_run_properties(run).over(&style);
        }
    }
    let mut runs = Vec::new();
    for node in paragraph.child_elements() {
        let mut text = match node.local_name() {
            "r" | "fld" => child(node, "t").map_or_else(String::new, E::descendant_text),
            "br" => "\n".to_owned(),
            "m" => {
                let own = first_deep(node, "rPr", 0)
                    .map(shape_run_properties)
                    .unwrap_or_default()
                    .over(&style);
                let Some(formula) = node.formula(own.size_pt.unwrap_or(DEFAULT_SIZE_PT)) else {
                    continue;
                };
                let (Some(runs_left), Some(chars_left)) = (
                    budget.checked_sub(1),
                    chars.checked_sub(formula.items.len()),
                ) else {
                    break;
                };
                (*budget, *chars) = (runs_left, chars_left);
                runs.push(ChartShapeRun {
                    text: String::new(),
                    style: own,
                    formula: Some(formula),
                });
                continue;
            }
            _ => continue,
        };
        match text.char_indices().nth(*chars) {
            Some((end, _)) => {
                text.truncate(end);
                *chars = 0;
            }
            None => *chars -= text.chars().count(),
        }
        let Some(remaining) = budget.checked_sub(1) else {
            break;
        };
        *budget = remaining;
        runs.push(ChartShapeRun {
            text,
            style: child(node, "rPr")
                .map_or(style.clone(), |run| shape_run_properties(run).over(&style)),
            formula: None,
        });
    }
    let style = match child(paragraph, "endParaRPr") {
        Some(end) if runs.is_empty() => shape_run_properties(end).over(&style),
        _ => style,
    };
    ChartShapeParagraph {
        align: align.map(str::to_owned),
        style,
        runs,
    }
}

/// [`run_properties`] without a theme font reference such as `+mn-lt`, which
/// names no family a host could load.
fn shape_run_properties<E: ChartXml>(run: &E) -> ChartTextProperties {
    let mut properties = run_properties(run);
    if properties
        .font
        .as_deref()
        .is_some_and(|font| font.starts_with('+'))
    {
        properties.font = None;
    }
    properties
}
