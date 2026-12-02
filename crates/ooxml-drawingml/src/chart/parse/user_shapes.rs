//! The `c:userShapes` part (ISO/IEC 29500-1 21.3): shapes a chart lays over
//! itself, anchored as fractions of the chart frame.

use super::{
    ChartXml, MAX_DEEP_DEPTH, child, children, parse_fill, parse_index, parse_line, parse_number,
    run_properties,
};
use crate::chart::model::{
    ChartFill, ChartLine, ChartManualLayout, ChartShapeParagraph, ChartShapeRun, ChartShapeText,
    ChartTextProperties, ChartUserShape, ChartUserShapeAnchor,
};

const MAX_USER_SHAPES: usize = 1_024;
/// Runs, breaks and paragraphs one shape's text may hold.
const MAX_SHAPE_RUNS: usize = 4_096;
/// `a:bodyPr` left, top, right and bottom insets when it sets none, in EMU.
const DEFAULT_INSETS_EMU: [f64; 4] = [91_440.0, 45_720.0, 91_440.0, 45_720.0];

/// The shapes a `c:userShapes` root draws, in paint order. Pictures,
/// connectors and graphic frames are skipped.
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
    if shapes.len() >= MAX_USER_SHAPES {
        return;
    }
    match element.local_name() {
        "sp" => shapes.push(parse_shape(element, anchor, bounds)),
        "grpSp" if depth < MAX_DEEP_DEPTH => {
            let Some(group) = transform(element, "grpSpPr") else {
                return;
            };
            for member in element.child_elements() {
                let placed =
                    match transform(member, "spPr").or_else(|| transform(member, "grpSpPr")) {
                        Some(own) => match group_child_bounds(&group, &own, bounds) {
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
    off: (f64, f64),
    ext: (f64, f64),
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
    Some(Transform {
        off: pair("off", "x", "y")?,
        ext: pair("ext", "cx", "cy")?,
        child_off: pair("chOff", "x", "y"),
        child_ext: pair("chExt", "cx", "cy"),
    })
}

/// Where `member` sits in the anchor's box: its offset and extent in the
/// group's child space, mapped onto the box the group itself fills.
fn group_child_bounds(
    group: &Transform,
    member: &Transform,
    outer: Option<ChartManualLayout>,
) -> Option<ChartManualLayout> {
    let (child_x, child_y) = group.child_off.unwrap_or(group.off);
    let (child_w, child_h) = group.child_ext.unwrap_or(group.ext);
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
        x: outer.x + (member.off.0 - child_x) / child_w * outer.w,
        y: outer.y + (member.off.1 - child_y) / child_h * outer.h,
        w: member.ext.0 / child_w * outer.w,
        h: member.ext.1 / child_h * outer.h,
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
    ChartUserShape {
        anchor,
        bounds,
        geometry: properties
            .and_then(|properties| child(properties, "prstGeom"))
            .and_then(|geometry| geometry.attribute(None, "prst"))
            .map(str::to_owned),
        fill: parse_fill(properties)
            .or_else(|| style_color(style, "fillRef").map(|color| ChartFill::Solid { color })),
        line,
        text: child(shape, "txBody")
            .map(|body| parse_text_body(body, style_color(style, "fontRef"))),
    }
}

/// The colour a `cdr:style` reference paints with. Index 0 of a fill or line
/// reference means none.
fn style_color<E: ChartXml>(style: Option<&E>, local: &str) -> Option<String> {
    let reference = child(style?, local)?;
    if parse_index(reference.attribute(None, "idx")) == Some(0.0) {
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
    let base = child(body, "lstStyle")
        .and_then(|list| child(list, "lvl1pPr"))
        .and_then(|level| child(level, "defRPr"))
        .map_or(base.clone(), |defaults| {
            shape_run_properties(defaults).over(&base)
        });
    let mut budget = MAX_SHAPE_RUNS;
    ChartShapeText {
        paragraphs: children(body, "p")
            .map_while(|paragraph| {
                budget = budget.checked_sub(1)?;
                Some(parse_paragraph(paragraph, &base, &mut budget))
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
    }
}

fn parse_paragraph<E: ChartXml>(
    paragraph: &E,
    base: &ChartTextProperties,
    budget: &mut usize,
) -> ChartShapeParagraph {
    let properties = child(paragraph, "pPr");
    let style = properties
        .and_then(|properties| child(properties, "defRPr"))
        .map_or(base.clone(), |defaults| {
            shape_run_properties(defaults).over(base)
        });
    let mut runs = Vec::new();
    for node in paragraph.child_elements() {
        let text = match node.local_name() {
            "r" | "fld" => child(node, "t").map_or_else(String::new, E::descendant_text),
            "br" => "\n".to_owned(),
            _ => continue,
        };
        let Some(remaining) = budget.checked_sub(1) else {
            break;
        };
        *budget = remaining;
        runs.push(ChartShapeRun {
            text,
            style: child(node, "rPr")
                .map_or(style.clone(), |run| shape_run_properties(run).over(&style)),
        });
    }
    let style = match child(paragraph, "endParaRPr") {
        Some(end) if runs.is_empty() => shape_run_properties(end).over(&style),
        _ => style,
    };
    ChartShapeParagraph {
        align: properties
            .and_then(|properties| properties.attribute(None, "algn"))
            .map(str::to_owned),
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
