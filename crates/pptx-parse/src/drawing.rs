use std::collections::{BTreeMap, HashMap, HashSet};

use ooxml_drawingml::{
    ColorValue, GradientFill, GradientStop, LineEnd, OuterShadow, PatternFill, ShapeEffects,
    ShapeFill, ShapeOutline, ShapeStyle, StyleReference,
};

use crate::PptxError;
use crate::custom_geometry::parse_custom_geometry;
use crate::fmath;
use crate::model::*;
use crate::relationships::Relationship;
use crate::theme::system_color_value;
use crate::xml::{ParseBudget, XmlElement, XmlNode, alternate_content_branch};

pub(crate) const MAX_SAFE_EMU: i64 = 1_000_000_000_000_000;
const ANGLE_UNITS_PER_DEGREE: f64 = 60_000.0;
const ADJUSTMENT_SCALE: f64 = 100_000.0;
/// `ST_TextPoint` bound: hundredths of a point, +/- 4000pt.
const MAX_TEXT_SPACING_HUNDREDTHS: i32 = 400_000;
/// Most `a:tab` stops one paragraph keeps.
const MAX_TAB_STOPS: usize = 64;

#[derive(Clone, Copy)]
pub(crate) struct GuideValue {
    pub(crate) value: f64,
    pub(crate) extent_power: f64,
}

impl GuideValue {
    fn scalar(value: f64) -> Self {
        Self {
            value,
            extent_power: 0.0,
        }
    }

    fn extent(value: f64) -> Self {
        Self {
            value,
            extent_power: 1.0,
        }
    }
}

pub(crate) struct CommonSlideData {
    pub name: Option<String>,
    pub background: Option<ShapeFill>,
    pub background_picture: Option<Box<PictureFill>>,
    pub background_reference: Option<StyleReference>,
    pub shapes: Vec<ShapeNode>,
}

pub(crate) fn common_slide_data(
    root: &XmlElement,
    relationships: &[Relationship],
    part: &str,
    budget: &mut ParseBudget<'_>,
    elements: ShapeElements,
) -> Result<CommonSlideData, PptxError> {
    common_slide_data_with_vml(
        root,
        relationships,
        part,
        budget,
        elements,
        &BTreeMap::new(),
    )
}

pub(crate) fn common_slide_data_with_vml(
    root: &XmlElement,
    relationships: &[Relationship],
    part: &str,
    budget: &mut ParseBudget<'_>,
    elements: ShapeElements,
    previews: &BTreeMap<String, PictureFill>,
) -> Result<CommonSlideData, PptxError> {
    let common = root.child("cSld");
    let name = common
        .and_then(|value| value.attribute("name"))
        .map(str::to_owned);
    let background_element = common.and_then(|value| value.child("bg"));
    let background = background_element.and_then(parse_background);
    let background_picture = background_element
        .and_then(|value| value.child("bgPr"))
        .and_then(|value| parse_picture_fill(value, relationships))
        .map(Box::new);
    let background_reference = background_element
        .and_then(|value| value.child("bgRef"))
        .map(parse_style_reference);
    let mut shapes = if let Some(tree) = common.and_then(|value| value.child("spTree")) {
        parse_shape_children(tree, relationships, part, budget, elements, previews, true)?
    } else {
        Vec::new()
    };
    resolve_group_fill(&mut shapes, None);
    Ok(CommonSlideData {
        name,
        background,
        background_picture,
        background_reference,
        shapes,
    })
}

fn click(properties: &XmlElement) -> Option<ShapeClick> {
    let link = properties.child("hlinkClick")?;
    let action = link.attribute("action").filter(|action| !action.is_empty());
    if matches!(action, Some("ppaction://media" | "ppaction://noaction")) {
        return None;
    }
    let relationship_id = link
        .attribute("r:id")
        .or_else(|| link.attribute_local("id"))
        .filter(|id| !id.is_empty());
    (action.is_some() || relationship_id.is_some()).then(|| ShapeClick {
        relationship_id: relationship_id.map(str::to_owned),
        action: action.map(str::to_owned),
    })
}

/// Click targets of a part's shapes by shape id. Ids that occur twice are left out.
pub(crate) fn shape_clicks(root: &XmlElement) -> BTreeMap<u32, ShapeClick> {
    fn collect(
        parent: &XmlElement,
        seen: &mut HashSet<u32>,
        targets: &mut BTreeMap<u32, ShapeClick>,
    ) {
        for shape in parent.child_elements() {
            if shape.local_name() == "AlternateContent" {
                if let Some(branch) = alternate_content_branch(shape) {
                    collect(branch, seen, targets);
                }
                continue;
            }
            if !ShapeElements::WithConnectors.contains(shape.local_name()) {
                continue;
            }
            if shape.local_name() == "grpSp" {
                collect(shape, seen, targets);
            }
            let Some(properties) = shape.child_elements().find_map(|nv| nv.child("cNvPr")) else {
                continue;
            };
            let Some(id) = properties.attribute("id").and_then(|id| id.parse().ok()) else {
                continue;
            };
            if id == 0 || !seen.insert(id) {
                targets.remove(&id);
            } else if let Some(target) = click(properties) {
                targets.insert(id, target);
            }
        }
    }

    let mut targets = BTreeMap::new();
    if let Some(tree) = root.child("cSld").and_then(|common| common.child("spTree")) {
        collect(tree, &mut HashSet::new(), &mut targets);
    }
    targets
}

/// Diagram ids can all be zero. Count visible nodes in layout order, including split labels.
pub(crate) fn diagram_clicks(
    root: &XmlElement,
    drawing: &DiagramDrawing,
    budget: &mut ParseBudget<'_>,
) -> Option<BTreeMap<u32, ShapeClick>> {
    fn walk(
        parent: &XmlElement,
        nodes: &mut std::slice::Iter<'_, ShapeNode>,
        ordinal: &mut u32,
        targets: &mut BTreeMap<u32, ShapeClick>,
        budget: &mut ParseBudget<'_>,
    ) -> Option<()> {
        for child in parent.child_elements() {
            if child.local_name() == "AlternateContent" {
                if let Some(branch) = alternate_content_branch(child) {
                    walk(branch, nodes, ordinal, targets, budget)?;
                }
                continue;
            }
            if !ShapeElements::WithConnectors.contains(child.local_name()) {
                continue;
            }
            let node = nodes.next()?;
            let (base, nv, transform) = match (node, child.local_name()) {
                (ShapeNode::Shape(shape), "sp" | "cxnSp") => (
                    &shape.base,
                    child.child("nvSpPr").or_else(|| child.child("nvCxnSpPr")),
                    child.child("spPr").and_then(|pr| pr.child("xfrm")),
                ),
                (ShapeNode::Picture(pic), "pic") => (
                    &pic.base,
                    child.child("nvPicPr"),
                    child.child("spPr").and_then(|pr| pr.child("xfrm")),
                ),
                (ShapeNode::GraphicFrame(frame), "graphicFrame") => (
                    &frame.base,
                    child.child("nvGraphicFramePr"),
                    child.child("xfrm"),
                ),
                (ShapeNode::Group(group), "grpSp") => (
                    &group.base,
                    child.child("nvGrpSpPr"),
                    child.child("grpSpPr").and_then(|pr| pr.child("xfrm")),
                ),
                _ => return None,
            };
            if *base != parse_base(nv, transform) {
                return None;
            }
            if !base.hidden {
                if let Some(target) = nv.and_then(|nv| nv.child("cNvPr")).and_then(click) {
                    targets.insert(*ordinal, target);
                }
                *ordinal += 1;
            }
            if let ShapeNode::Group(group) = node {
                if !base.hidden {
                    let mut children = group.children.iter();
                    walk(child, &mut children, ordinal, targets, budget)?;
                    if !children.as_slice().is_empty() {
                        return None;
                    }
                }
            } else if matches!(node, ShapeNode::Shape(_)) && child.child("txXfrm").is_some() {
                let mut shape = parse_shape(child, &[], "", budget, false).ok()?;
                if let Some(label) = take_diagram_label(child, &mut shape) {
                    if !matches!(nodes.next()?, ShapeNode::Shape(node) if node.base == label.base) {
                        return None;
                    }
                    *ordinal += u32::from(!base.hidden);
                }
            }
        }
        Some(())
    }

    let tree = root.descendants_named("spTree").first().copied()?;
    let mut nodes = drawing.shapes.iter();
    let mut targets = BTreeMap::new();
    let mut ordinal = 0;
    walk(tree, &mut nodes, &mut ordinal, &mut targets, budget)?;
    nodes.as_slice().is_empty().then_some(targets)
}

pub(crate) fn custom_prompt_shape_ids(root: &XmlElement) -> Vec<u32> {
    fn collect(parent: &XmlElement, ids: &mut Vec<u32>) {
        for child in parent.child_elements() {
            match child.local_name() {
                "sp" => {
                    let Some(non_visual) = child.child("nvSpPr") else {
                        continue;
                    };
                    let custom = non_visual
                        .child("nvPr")
                        .and_then(|value| value.child("ph"))
                        .and_then(|value| value.attribute("hasCustomPrompt"))
                        .is_some_and(parse_bool);
                    if custom
                        && let Some(id) = non_visual
                            .child("cNvPr")
                            .and_then(|value| value.attribute("id"))
                            .and_then(|value| value.parse().ok())
                    {
                        ids.push(id);
                    }
                }
                "grpSp" => collect(child, ids),
                "AlternateContent" => {
                    if let Some(branch) = alternate_content_branch(child) {
                        collect(branch, ids);
                    }
                }
                _ => {}
            }
        }
    }

    let mut ids = Vec::new();
    if let Some(tree) = root.child("cSld").and_then(|common| common.child("spTree")) {
        collect(tree, &mut ids);
        ids.sort_unstable();
        ids.dedup();
    }
    ids
}

pub(crate) fn parse_text_styles(root: &XmlElement) -> TextStyleSet {
    let Some(styles) = root.child("txStyles") else {
        return TextStyleSet::default();
    };
    TextStyleSet {
        title: parse_style_levels(styles.child("titleStyle")),
        body: parse_style_levels(styles.child("bodyStyle")),
        other: parse_style_levels(styles.child("otherStyle")),
    }
}

pub(crate) fn parse_style_levels(element: Option<&XmlElement>) -> Vec<ParagraphProperties> {
    let Some(element) = element else {
        return Vec::new();
    };
    let mut levels = vec![ParagraphProperties::default(); 9];
    let mut found = false;
    for child in element.child_elements() {
        let name = child.local_name();
        let Some(level) = name
            .strip_prefix("lvl")
            .and_then(|value| value.strip_suffix("pPr"))
            .and_then(|value| value.parse::<usize>().ok())
        else {
            continue;
        };
        if (1..=9).contains(&level) {
            levels[level - 1] = parse_paragraph_properties(Some(child));
            found = true;
        }
    }
    if found { levels } else { Vec::new() }
}

/// The shapes of a `ppt/diagrams/drawing#.xml`. Its `dsp:spTree` carries the
/// same elements a slide's does, in the same coordinates as the graphic frame
/// that names it, so it parses and draws like a group.
pub(crate) fn parse_diagram_drawing(
    root: &XmlElement,
    relationships: &[Relationship],
    part: &str,
    budget: &mut ParseBudget<'_>,
    elements: ShapeElements,
) -> Result<Vec<ShapeNode>, PptxError> {
    let Some(tree) = root.descendants_named("spTree").first().copied() else {
        return Ok(Vec::new());
    };
    parse_shape_children(
        tree,
        relationships,
        part,
        budget,
        elements,
        &BTreeMap::new(),
        false,
    )
}

const MAX_DIAGRAM_DEPTH: usize = 32;
const MAX_DIAGRAM_SHAPES: usize = 4_096;
pub(crate) const DIAGRAM_EXTENT_EMU: i64 = 914_400;

#[derive(Clone, Copy)]
pub(crate) enum BasicLayout {
    List,
    Process,
    Hierarchy,
}

struct DiagramBox {
    paragraphs: Vec<(u32, String)>,
}

struct RawDiagramPoint {
    id: String,
    is_doc: bool,
    paragraphs: Vec<String>,
}

struct DiagramTreeNode {
    paragraphs: Vec<String>,
    children: Vec<DiagramTreeNode>,
}

pub(crate) fn layout_basic_diagram(
    data_root: &XmlElement,
    kind: BasicLayout,
    part: &str,
    budget: &mut ParseBudget<'_>,
) -> Result<Vec<ShapeNode>, PptxError> {
    let nodes = parse_data_model_points(data_root);
    if nodes.is_empty() {
        return Ok(Vec::new());
    }
    let boxes = build_diagram_boxes(&nodes, kind);
    if boxes.is_empty() {
        return Ok(Vec::new());
    }
    let width = DIAGRAM_EXTENT_EMU as f64;
    let height = DIAGRAM_EXTENT_EMU as f64;
    match kind {
        BasicLayout::Hierarchy => layout_hierarchy(&boxes, width, height, part, budget),
        BasicLayout::List | BasicLayout::Process => {
            layout_linear(&boxes, width, height, kind, part, budget)
        }
    }
}

pub(crate) fn classify_layout(root: &XmlElement) -> BasicLayout {
    if layout_contains(
        root,
        &[
            "cycle", "matrix", "pyramid", "radial", "venn", "target", "gear",
        ],
    ) {
        return BasicLayout::List;
    }
    if layout_contains(
        root,
        &["hierarchy", "organization chart", "org chart", "orgchart"],
    ) {
        return BasicLayout::Hierarchy;
    }
    if layout_contains(root, &["chevron", "process"]) {
        return BasicLayout::Process;
    }
    BasicLayout::List
}

fn layout_contains(root: &XmlElement, needles: &[&str]) -> bool {
    let contains = |value: &str| {
        needles.iter().any(|needle| {
            value
                .as_bytes()
                .windows(needle.len())
                .any(|window| window.eq_ignore_ascii_case(needle.as_bytes()))
        })
    };
    root.attributes.values().any(|value| contains(value))
        || root.children.iter().any(|child| match child {
            XmlNode::Element(child) => layout_contains(child, needles),
            XmlNode::Text(text) => contains(text),
        })
}

fn parse_data_model_points(root: &XmlElement) -> Vec<DiagramTreeNode> {
    let mut points = Vec::new();
    let mut connections: HashMap<String, Vec<(u32, usize, String)>> = HashMap::new();
    let mut connection_order = 0;
    collect_diagram_data(
        root,
        &mut points,
        &mut connections,
        &mut connection_order,
        0,
    );
    for list in connections.values_mut() {
        list.sort_by_key(|(ord, index, _)| (*ord, *index));
    }
    let mut by_id = HashMap::with_capacity(points.len());
    for point in &points {
        by_id.entry(point.id.as_str()).or_insert(point);
    }
    let mut has_non_doc_parent = HashSet::new();
    for (src, children) in &connections {
        let from_doc = by_id.get(src.as_str()).is_some_and(|point| point.is_doc);
        if !from_doc && by_id.contains_key(src.as_str()) {
            for (_, _, dest) in children {
                has_non_doc_parent.insert(dest.as_str());
            }
        }
    }
    let mut visited = HashSet::new();
    let mut roots = Vec::new();
    for point in points.iter().filter(|point| point.is_doc) {
        roots.extend(build_point_subtree(
            &point.id,
            &by_id,
            &connections,
            &mut visited,
            0,
        ));
    }
    for point in &points {
        if !point.is_doc
            && !point.paragraphs.is_empty()
            && !has_non_doc_parent.contains(point.id.as_str())
            && !visited.contains(point.id.as_str())
        {
            roots.extend(build_point_subtree(
                &point.id,
                &by_id,
                &connections,
                &mut visited,
                0,
            ));
        }
    }
    for point in &points {
        if !point.is_doc && !point.paragraphs.is_empty() && !visited.contains(point.id.as_str()) {
            roots.extend(build_point_subtree(
                &point.id,
                &by_id,
                &connections,
                &mut visited,
                0,
            ));
        }
    }
    roots
}

fn collect_diagram_data(
    element: &XmlElement,
    points: &mut Vec<RawDiagramPoint>,
    connections: &mut HashMap<String, Vec<(u32, usize, String)>>,
    connection_order: &mut usize,
    depth: usize,
) {
    if depth > MAX_DIAGRAM_DEPTH {
        return;
    }
    match element.local_name() {
        "pt" if points.len() < MAX_DIAGRAM_SHAPES => {
            let point_type = element.attribute("type");
            let is_doc = point_type == Some("doc");
            let paragraphs = if matches!(point_type, Some("doc" | "pres" | "parTrans" | "sibTrans"))
            {
                Vec::new()
            } else {
                collect_point_paragraphs(element)
            };
            if is_doc || !paragraphs.is_empty() || element.attribute("modelId").is_some() {
                let id = element
                    .attribute("modelId")
                    .map(str::to_owned)
                    .unwrap_or_else(|| points.len().to_string());
                points.push(RawDiagramPoint {
                    id,
                    is_doc,
                    paragraphs,
                });
            }
        }
        "cxn" if matches!(element.attribute("type"), None | Some("parOf")) => {
            if let (Some(src), Some(dest)) =
                (element.attribute("srcId"), element.attribute("destId"))
                && *connection_order < MAX_DIAGRAM_SHAPES
            {
                let ord = element
                    .attribute("srcOrd")
                    .and_then(|value| value.parse::<u32>().ok())
                    .unwrap_or(u32::MAX);
                connections.entry(src.to_owned()).or_default().push((
                    ord,
                    *connection_order,
                    dest.to_owned(),
                ));
                *connection_order += 1;
            }
        }
        _ => {}
    }
    for child in element.child_elements() {
        collect_diagram_data(child, points, connections, connection_order, depth + 1);
    }
}

fn build_point_subtree<'a>(
    id: &str,
    by_id: &HashMap<&'a str, &'a RawDiagramPoint>,
    connections: &HashMap<String, Vec<(u32, usize, String)>>,
    visited: &mut HashSet<String>,
    depth: usize,
) -> Vec<DiagramTreeNode> {
    if depth > MAX_DIAGRAM_DEPTH
        || visited.len() >= MAX_DIAGRAM_SHAPES
        || !visited.insert(id.to_owned())
    {
        return Vec::new();
    }
    let mut children = Vec::new();
    if let Some(edges) = connections.get(id) {
        for (_, _, dest) in edges {
            children.extend(build_point_subtree(
                dest,
                by_id,
                connections,
                visited,
                depth + 1,
            ));
            if visited.len() >= MAX_DIAGRAM_SHAPES {
                break;
            }
        }
    }
    if let Some(point) = by_id.get(id)
        && !point.is_doc
        && !point.paragraphs.is_empty()
    {
        vec![DiagramTreeNode {
            paragraphs: point.paragraphs.clone(),
            children,
        }]
    } else {
        children
    }
}

fn collect_point_paragraphs(element: &XmlElement) -> Vec<String> {
    let mut paragraphs = Vec::new();
    collect_paragraphs_from_element(element, &mut paragraphs, 0);
    if paragraphs.is_empty() {
        let text = collect_point_text(element, 0).trim().to_owned();
        if !text.is_empty() {
            paragraphs.push(text);
        }
    }
    paragraphs
}

fn collect_paragraphs_from_element(
    element: &XmlElement,
    paragraphs: &mut Vec<String>,
    depth: usize,
) {
    if depth > MAX_DIAGRAM_DEPTH || paragraphs.len() >= MAX_DIAGRAM_SHAPES {
        return;
    }
    if element.local_name() == "p" {
        let text = collect_point_text(element, depth + 1).trim().to_owned();
        if !text.is_empty() {
            paragraphs.push(text);
        }
        return;
    }
    for child in element.child_elements() {
        collect_paragraphs_from_element(child, paragraphs, depth + 1);
    }
}

fn collect_point_text(element: &XmlElement, depth: usize) -> String {
    if depth > MAX_DIAGRAM_DEPTH {
        return String::new();
    }
    let mut text = String::new();
    if element.local_name() == "t" && element.child_elements().next().is_none() {
        text.push_str(&element.text_content());
    }
    for child in element.child_elements() {
        text.push_str(&collect_point_text(child, depth + 1));
    }
    text
}

fn build_diagram_boxes(nodes: &[DiagramTreeNode], kind: BasicLayout) -> Vec<DiagramBox> {
    let mut boxes = Vec::new();
    match kind {
        BasicLayout::List => {
            for node in nodes.iter().take(MAX_DIAGRAM_SHAPES) {
                let mut paragraphs: Vec<(u32, String)> = node
                    .paragraphs
                    .iter()
                    .take(MAX_DIAGRAM_SHAPES)
                    .map(|text| (0, text.clone()))
                    .collect();
                append_bullet_children(&node.children, &mut paragraphs, 1);
                if !paragraphs.is_empty() {
                    boxes.push(DiagramBox { paragraphs });
                }
            }
        }
        BasicLayout::Process | BasicLayout::Hierarchy => {
            flatten_nodes_to_boxes(nodes, &mut boxes, 0);
        }
    }
    boxes
}

fn append_bullet_children(
    children: &[DiagramTreeNode],
    paragraphs: &mut Vec<(u32, String)>,
    depth: usize,
) {
    if depth > MAX_DIAGRAM_DEPTH || paragraphs.len() >= MAX_DIAGRAM_SHAPES {
        return;
    }
    let level = (depth as u32).min(8);
    for child in children {
        for text in &child.paragraphs {
            if paragraphs.len() >= MAX_DIAGRAM_SHAPES {
                return;
            }
            paragraphs.push((level, text.clone()));
        }
        append_bullet_children(&child.children, paragraphs, depth + 1);
    }
}

fn flatten_nodes_to_boxes(nodes: &[DiagramTreeNode], boxes: &mut Vec<DiagramBox>, depth: usize) {
    if depth > MAX_DIAGRAM_DEPTH || boxes.len() >= MAX_DIAGRAM_SHAPES {
        return;
    }
    for node in nodes {
        if boxes.len() >= MAX_DIAGRAM_SHAPES {
            return;
        }
        let paragraphs: Vec<(u32, String)> = node
            .paragraphs
            .iter()
            .take(MAX_DIAGRAM_SHAPES)
            .map(|text| (0, text.clone()))
            .collect();
        if !paragraphs.is_empty() {
            boxes.push(DiagramBox { paragraphs });
        }
        flatten_nodes_to_boxes(&node.children, boxes, depth + 1);
    }
}

fn layout_linear(
    items: &[DiagramBox],
    frame_width: f64,
    frame_height: f64,
    kind: BasicLayout,
    part: &str,
    budget: &mut ParseBudget<'_>,
) -> Result<Vec<ShapeNode>, PptxError> {
    let count = items.len() as f64;
    let gap = (frame_width * 0.04)
        .min(182_880.0)
        .min(frame_width * 0.5 / (count + 1.0));
    let width = ((frame_width - gap * (count + 1.0)) / count).max(1.0);
    let height = (frame_height * 0.45).max(1.0);
    let y = ((frame_height - height) / 2.0).max(0.0);
    let shape_type = if matches!(kind, BasicLayout::Process) {
        "chevron"
    } else {
        "roundRect"
    };
    items
        .iter()
        .enumerate()
        .map(|(index, item)| {
            fallback_shape(
                index,
                item,
                shape_type,
                gap + index as f64 * (width + gap),
                y,
                width,
                height,
                part,
                budget,
            )
        })
        .collect()
}

fn layout_hierarchy(
    items: &[DiagramBox],
    frame_width: f64,
    frame_height: f64,
    part: &str,
    budget: &mut ParseBudget<'_>,
) -> Result<Vec<ShapeNode>, PptxError> {
    let mut shapes = Vec::with_capacity(items.len());
    let top_width = (frame_width * 0.38).max(1.0);
    let height = (frame_height * 0.22).max(1.0);
    shapes.push(fallback_shape(
        0,
        &items[0],
        "roundRect",
        ((frame_width - top_width) / 2.0).max(0.0),
        frame_height * 0.08,
        top_width,
        height,
        part,
        budget,
    )?);
    let children = &items[1..];
    if children.is_empty() {
        return Ok(shapes);
    }
    let count = children.len() as f64;
    let gap = (frame_width * 0.04)
        .min(182_880.0)
        .min(frame_width * 0.5 / (count + 1.0));
    let child_width = ((frame_width - gap * (count + 1.0)) / count).max(1.0);
    let y = frame_height * 0.58;
    for (index, child) in children.iter().enumerate() {
        shapes.push(fallback_shape(
            index + 1,
            child,
            "roundRect",
            gap + index as f64 * (child_width + gap),
            y,
            child_width,
            height,
            part,
            budget,
        )?);
    }
    Ok(shapes)
}

#[allow(clippy::too_many_arguments)]
fn fallback_shape(
    index: usize,
    item: &DiagramBox,
    shape_type: &str,
    x: f64,
    y: f64,
    width: f64,
    height: f64,
    part: &str,
    budget: &mut ParseBudget<'_>,
) -> Result<ShapeNode, PptxError> {
    budget.charge_shape(part)?;
    let has_bullets = item.paragraphs.iter().any(|(level, _)| *level > 0);
    let mut paragraphs = Vec::with_capacity(item.paragraphs.len());
    for (level, text) in &item.paragraphs {
        budget.charge_paragraph(part)?;
        budget.charge_run(part)?;
        let is_bullet = *level > 0;
        let align = if is_bullet || has_bullets { "l" } else { "ctr" };
        paragraphs.push(TextParagraph {
            properties: ParagraphProperties {
                alignment: Some(align.to_owned()),
                level: *level,
                bullet: is_bullet.then(|| Bullet::Character {
                    value: "\u{2022}".to_owned(),
                }),
                ..ParagraphProperties::default()
            },
            runs: vec![TextRun {
                text: text.clone(),
                properties: RunProperties {
                    font_size_pt: Some(18.0),
                    color: Some(ColorValue {
                        theme_color: Some("lt1".to_owned()),
                        ..ColorValue::default()
                    }),
                    ..RunProperties::default()
                },
                field_id: None,
                field_type: None,
                line_break: false,
            }],
            end_properties: None,
        });
    }
    Ok(ShapeNode::Shape(Shape {
        base: ShapeBase {
            id: (index + 1) as u32,
            name: format!("Diagram Shape {}", index + 1),
            title: None,
            description: None,
            decorative: false,
            hidden: false,
            placeholder: None,
            transform: ShapeTransform {
                x: x.round() as i64,
                y: y.round() as i64,
                width: width.round().max(1.0) as i64,
                height: height.round().max(1.0) as i64,
                ..ShapeTransform::default()
            },
        },
        has_preset_geometry: true,
        geometry: shape_type.to_owned(),
        paths: Vec::new(),
        adjust_values: BTreeMap::new(),
        use_bg_fill: false,
        style: None,
        fill: Some(ShapeFill {
            fill_type: "solid".to_owned(),
            color: Some(ColorValue {
                theme_color: Some("accent1".to_owned()),
                ..ColorValue::default()
            }),
            gradient: None,
            pattern: None,
        }),
        picture_fill: None,
        outline: Some(ShapeOutline {
            width: Some(9_525.0),
            color: Some(ColorValue {
                theme_color: Some("dk1".to_owned()),
                ..ColorValue::default()
            }),
            ..ShapeOutline::default()
        }),
        effects: None,
        text: Some(TextBody {
            anchor: Some("ctr".to_owned()),
            vertical: None,
            compat_line_spacing: None,
            space_first_last_para: None,
            autofit: Some(TextAutofit::Normal {
                font_scale: None,
                line_space_reduction: None,
            }),
            wrap: Some(true),
            vertical_overflow: None,
            horizontal_overflow: None,
            num_col: None,
            spc_col: None,
            rtl_col: None,
            inset_left: None,
            inset_top: None,
            inset_right: None,
            inset_bottom: None,
            list_style: Vec::new(),
            default_list_style: None,
            paragraphs,
        }),
    }))
}

fn parse_shape_children(
    parent: &XmlElement,
    relationships: &[Relationship],
    part: &str,
    budget: &mut ParseBudget<'_>,
    elements: ShapeElements,
    previews: &BTreeMap<String, PictureFill>,
    patterns: bool,
) -> Result<Vec<ShapeNode>, PptxError> {
    let mut shapes = Vec::new();
    for child in parent.child_elements() {
        if child.local_name() == "AlternateContent" {
            if let Some(branch) = alternate_content_branch(child) {
                shapes.extend(parse_shape_children(
                    branch,
                    relationships,
                    part,
                    budget,
                    elements,
                    previews,
                    patterns,
                )?);
            }
            continue;
        }
        let shape = match child.local_name() {
            "cxnSp" if elements == ShapeElements::WithoutConnectors => None,
            "sp" | "cxnSp" => {
                let mut shape = parse_shape(child, relationships, part, budget, patterns)?;
                // Only the drawing of a diagram is parsed without patterns.
                let label = if patterns {
                    None
                } else {
                    take_diagram_label(child, &mut shape)
                };
                shapes.push(ShapeNode::Shape(shape));
                label.map(ShapeNode::Shape)
            }
            "pic" => Some(ShapeNode::Picture(parse_picture(
                child,
                relationships,
                part,
                budget,
            )?)),
            "graphicFrame" => Some(ShapeNode::GraphicFrame(parse_graphic_frame(
                child,
                relationships,
                part,
                budget,
                previews,
            )?)),
            "grpSp" => Some(ShapeNode::Group(parse_group(
                child,
                relationships,
                part,
                budget,
                elements,
                previews,
                patterns,
            )?)),
            _ => None,
        };
        if let Some(shape) = shape {
            shapes.push(shape);
        }
    }
    Ok(shapes)
}

/// Moves the text of a `dsp:sp` into an unpainted shape at its `dsp:txXfrm`,
/// whose rotation adds to the shape's own. A vertical flip turns text by 180°.
fn take_diagram_label(element: &XmlElement, shape: &mut Shape) -> Option<Shape> {
    let mut transform = parse_transform(Some(element.child("txXfrm")?));
    if transform.width <= 0 || transform.height <= 0 {
        return None;
    }
    // A label that draws nothing would still cover a link below it.
    let has_text = |body: &mut TextBody| {
        let mut runs = body.paragraphs.iter().flat_map(|para| &para.runs);
        runs.any(|run| !run.text.trim().is_empty())
    };
    let text = shape.text.take_if(has_text)?;
    let own = &shape.base.transform;
    let flipped = if own.flip_v { 180.0 } else { 0.0 };
    transform.rotation_deg = (transform.rotation_deg + own.rotation_deg + flipped) % 360.0;
    Some(Shape {
        base: ShapeBase {
            id: shape.base.id,
            name: shape.base.name.clone(),
            title: None,
            description: None,
            decorative: false,
            hidden: shape.base.hidden,
            placeholder: None,
            transform,
        },
        geometry: "rect".to_owned(),
        has_preset_geometry: true,
        paths: Vec::new(),
        style: shape
            .style
            .as_ref()
            .and_then(|style| style.font_color.clone())
            .map(|color| {
                Box::new(ShapeStyle {
                    font_color: Some(color),
                    ..ShapeStyle::default()
                })
            }),
        adjust_values: BTreeMap::new(),
        use_bg_fill: false,
        fill: Some(ShapeFill::named("none")),
        picture_fill: None,
        outline: None,
        effects: None,
        text: Some(text),
    })
}

fn parse_shape(
    element: &XmlElement,
    relationships: &[Relationship],
    part: &str,
    budget: &mut ParseBudget<'_>,
    patterns: bool,
) -> Result<Shape, PptxError> {
    budget.charge_shape(part)?;
    let properties = element.child("spPr");
    let transform = properties.and_then(|value| value.child("xfrm"));
    let fill = properties.and_then(if patterns && element.local_name() == "sp" {
        parse_pattern_capable_fill
    } else {
        parse_fill
    });
    Ok(Shape {
        paths: properties
            .filter(|value| value.child("prstGeom").is_none())
            .and_then(|value| value.child("custGeom"))
            .and_then(|custom| {
                parse_custom_geometry(custom, parse_custom_shape_extent(transform), budget)
            })
            .unwrap_or_default(),
        base: parse_base(
            element
                .child("nvSpPr")
                .or_else(|| element.child("nvCxnSpPr")),
            transform,
        ),
        geometry: parse_geometry(properties),
        has_preset_geometry: properties.is_some_and(|value| value.child("prstGeom").is_some()),
        use_bg_fill: element.attribute("useBgFill").is_some_and(parse_bool),
        adjust_values: parse_adjust_values(properties, parse_shape_extent(transform)),
        picture_fill: properties
            .and_then(|value| parse_picture_fill(value, relationships))
            .map(Box::new),
        outline: properties.and_then(parse_outline),
        effects: properties.and_then(parse_effects),
        style: parse_shape_style(
            element.child("style"),
            properties,
            fill.as_ref().is_some_and(|fill| fill.pattern.is_some()),
        )
        .map(Box::new),
        fill,
        text: element
            .child("txBody")
            .map(|body| parse_text_body_raw(body, part, budget))
            .transpose()?,
    })
}

fn parse_picture(
    element: &XmlElement,
    relationships: &[Relationship],
    part: &str,
    budget: &mut ParseBudget<'_>,
) -> Result<Picture, PptxError> {
    budget.charge_shape(part)?;
    let properties = element.child("spPr");
    let blip_fill = element.child("blipFill").or_else(|| {
        element
            .child("AlternateContent")
            .and_then(alternate_content_branch)
            .and_then(|branch| branch.child("blipFill"))
    });
    let relationship_id = blip_fill
        .and_then(|value| value.child("blip"))
        .and_then(|blip| blip_relationship_id(blip, relationships))
        .map(str::to_owned);
    let media_part_path = relationship_id
        .as_deref()
        .and_then(|id| relationship_target(relationships, id));
    let transform = properties.and_then(|value| value.child("xfrm"));
    Ok(Picture {
        paths: properties
            .filter(|value| value.child("prstGeom").is_none())
            .and_then(|value| value.child("custGeom"))
            .and_then(|custom| {
                parse_custom_geometry(custom, parse_custom_shape_extent(transform), budget)
            })
            .unwrap_or_default(),
        base: parse_base(element.child("nvPicPr"), transform),
        aspect_ratio_locked: element
            .child("nvPicPr")
            .and_then(|value| value.child("cNvPicPr"))
            .and_then(|value| value.child("picLocks"))
            .and_then(|value| value.attribute("noChangeAspect"))
            .is_some_and(parse_bool),
        relationship_id,
        media_part_path,
        crop: parse_crop(blip_fill.and_then(|value| value.child("srcRect"))),
        effects: parse_blip_effects(blip_fill.and_then(|value| value.child("blip"))),
        geometry: parse_geometry(properties),
        adjust_values: parse_adjust_values(properties, parse_shape_extent(transform)),
        fill: properties.and_then(parse_fill),
        outline: properties.and_then(parse_outline),
        shape_effects: properties.and_then(parse_effects),
        style: parse_shape_style(element.child("style"), properties, false).map(Box::new),
    })
}

/// The `a:ext` uri Office writes a blip's SVG relationship under.
const SVG_BLIP_EXTENSION_URI: &str = "{96DAC541-7B7A-43D3-8B79-37D633B846F1}";

/// The image one `a:blip` embeds: its own relationship, else the one its SVG
/// extension carries.
fn blip_relationship_id<'a>(
    blip: &'a XmlElement,
    relationships: &[Relationship],
) -> Option<&'a str> {
    let own = embed_relationship_id(blip);
    let svg = svg_blip(blip).and_then(embed_relationship_id);
    [own, svg]
        .into_iter()
        .flatten()
        .find(|id| relationship_target(relationships, id).is_some())
        .or(own)
        .or(svg)
}

fn embed_relationship_id(element: &XmlElement) -> Option<&str> {
    element
        .attribute("r:embed")
        .or_else(|| element.attribute_local("embed"))
        .filter(|id| !id.is_empty())
}

fn svg_blip(blip: &XmlElement) -> Option<&XmlElement> {
    blip.child("extLst")?
        .children_named("ext")
        .filter(|extension| {
            extension
                .attribute("uri")
                .is_some_and(|uri| uri.eq_ignore_ascii_case(SVG_BLIP_EXTENSION_URI))
        })
        .find_map(|extension| extension.child("svgBlip"))
}

/// Reads supported bitmap effects in document order.
fn parse_blip_effects(blip: Option<&XmlElement>) -> Vec<BlipEffect> {
    let Some(blip) = blip else {
        return Vec::new();
    };
    blip.child_elements()
        .filter_map(|child| match child.local_name() {
            "biLevel" => Some(BlipEffect::BiLevel {
                threshold: percentage_attribute(child, "thresh").unwrap_or(0.5),
            }),
            "grayscl" => Some(BlipEffect::Grayscale),
            "alphaModFix" => Some(BlipEffect::Alpha {
                amount: percentage_attribute(child, "amt").unwrap_or(1.0),
            }),
            "lum" => Some(BlipEffect::Luminance {
                brightness: fixed_percentage_attribute(child, "bright").unwrap_or(0.0),
                contrast: fixed_percentage_attribute(child, "contrast").unwrap_or(0.0),
            }),
            "duotone" => {
                let mut colors = child.child_elements().filter_map(parse_color_element);
                Some(BlipEffect::Duotone {
                    shadow: colors.next(),
                    highlight: colors.next(),
                })
            }
            "clrChange" => Some(BlipEffect::ColorChange {
                from: child.child("clrFrom").and_then(parse_color_container),
                to: child.child("clrTo").and_then(parse_color_container),
                use_alpha: child.attribute("useA").map(parse_bool).unwrap_or(true),
            }),
            _ => None,
        })
        .collect()
}

fn parse_graphic_frame(
    element: &XmlElement,
    relationships: &[Relationship],
    part: &str,
    budget: &mut ParseBudget<'_>,
    previews: &BTreeMap<String, PictureFill>,
) -> Result<GraphicFrame, PptxError> {
    budget.charge_shape(part)?;
    let base = parse_base(element.child("nvGraphicFramePr"), element.child("xfrm"));
    let data = element
        .child("graphic")
        .and_then(|value| value.child("graphicData"));
    let frame_data = if let Some(table) = data.and_then(|value| value.child("tbl")) {
        GraphicFrameData::Table(parse_table(table, relationships, part, budget)?)
    } else if let Some(chart) =
        data.and_then(|value| value.descendants_named("chart").first().copied())
    {
        let relationship_id = chart
            .attribute("r:id")
            .or_else(|| chart.attribute_local("id"))
            .unwrap_or_default()
            .to_owned();
        GraphicFrameData::Chart {
            part_path: relationship_target(relationships, &relationship_id),
            relationship_id,
        }
    } else if let Some(ids) =
        data.and_then(|value| value.descendants_named("relIds").first().copied())
    {
        let relationship_ids = ids
            .attributes
            .iter()
            .filter(|(key, _)| {
                let name = key.split_once(':').filter(|(prefix, _)| *prefix != "xmlns");
                name.is_some_and(|(_, local)| matches!(local, "dm" | "lo" | "qs" | "cs"))
            })
            .map(|(_, value)| value.clone())
            .collect();
        let data_id = ids
            .attribute("r:dm")
            .or_else(|| ids.attribute_local("dm"))
            .unwrap_or_default();
        GraphicFrameData::Diagram {
            drawing_part_path: diagram_drawing_target(relationships, data_id),
            relationship_ids,
        }
    } else {
        let uri = data.and_then(|value| value.attribute("uri"));
        let object = data
            .filter(|_| uri == Some("http://schemas.openxmlformats.org/presentationml/2006/ole"))
            .and_then(|value| {
                value
                    .child("AlternateContent")
                    .and_then(|alternate| alternate.child("Fallback"))
                    .unwrap_or(value)
                    .child("oleObj")
            });
        let picture = object
            .and_then(|object| object.child("pic"))
            .map(|picture| parse_picture(picture, relationships, part, budget))
            .transpose()?
            .or_else(|| {
                let preview = object
                    .and_then(|object| object.attribute("spid"))
                    .and_then(|spid| previews.get(spid))?;
                Some(Picture {
                    base: base.clone(),
                    aspect_ratio_locked: false,
                    relationship_id: None,
                    media_part_path: preview.media_part_path.clone(),
                    crop: PictureCrop::default(),
                    effects: Vec::new(),
                    geometry: "rect".to_owned(),
                    paths: Vec::new(),
                    adjust_values: BTreeMap::new(),
                    fill: None,
                    outline: None,
                    shape_effects: None,
                    style: None,
                })
            })
            .map(Box::new);
        GraphicFrameData::Unknown {
            uri: uri.map(str::to_owned),
            picture,
        }
    };
    Ok(GraphicFrame {
        base,
        data: frame_data,
    })
}

fn parse_table(
    table: &XmlElement,
    relationships: &[Relationship],
    part: &str,
    budget: &mut ParseBudget<'_>,
) -> Result<Table, PptxError> {
    let mut rows = Vec::new();
    for row in table.children_named("tr") {
        let mut cells = Vec::new();
        for cell in row.children_named("tc") {
            cells.push(parse_table_cell(cell, relationships, part, budget)?);
        }
        rows.push(TableRow {
            height: numeric_attribute(Some(row), "h").unwrap_or_default().max(0),
            cells,
        });
    }
    Ok(Table {
        grid: table
            .child("tblGrid")
            .into_iter()
            .flat_map(|grid| grid.children_named("gridCol"))
            .map(|column| {
                numeric_attribute(Some(column), "w")
                    .unwrap_or_default()
                    .max(0)
            })
            .collect(),
        properties: parse_table_properties(table.child("tblPr")),
        rows,
    })
}

fn parse_table_properties(properties: Option<&XmlElement>) -> TableProperties {
    let flag = |name: &str| {
        properties
            .and_then(|value| value.attribute(name))
            .is_some_and(parse_bool)
    };
    TableProperties {
        first_row: flag("firstRow"),
        last_row: flag("lastRow"),
        first_col: flag("firstCol"),
        last_col: flag("lastCol"),
        band_row: flag("bandRow"),
        band_col: flag("bandCol"),
        style_id: properties
            .and_then(|value| value.child("tableStyleId"))
            .map(|value| value.text_content())
            .filter(|value| !value.is_empty()),
    }
}

fn parse_table_cell(
    cell: &XmlElement,
    relationships: &[Relationship],
    part: &str,
    budget: &mut ParseBudget<'_>,
) -> Result<TableCell, PptxError> {
    let properties = cell.child("tcPr");
    let mut text = cell
        .child("txBody")
        .map(|body| parse_text_body(body, part, budget))
        .transpose()?
        .unwrap_or_default();
    apply_cell_text_properties(&mut text, properties);
    let merged = ["hMerge", "vMerge"]
        .iter()
        .any(|name| cell.attribute(name).is_some_and(parse_bool));
    Ok(TableCell {
        text,
        grid_span: span_attribute(cell, "gridSpan"),
        row_span: span_attribute(cell, "rowSpan"),
        merged,
        fill: properties.and_then(parse_fill),
        picture_fill: properties.and_then(|value| parse_picture_fill(value, relationships)),
        borders: parse_cell_borders(properties),
    })
}

/// `a:tcPr` outranks the cell's own `a:bodyPr`, which PowerPoint ignores.
fn apply_cell_text_properties(text: &mut TextBody, properties: Option<&XmlElement>) {
    let Some(properties) = properties else {
        return;
    };
    if let Some(anchor) = properties.attribute("anchor") {
        text.anchor = Some(anchor.to_owned());
    }
    if let Some(vertical) = properties.attribute("vert") {
        text.vertical = Some(vertical.to_owned());
    }
    text.inset_left = numeric_attribute(Some(properties), "marL").or(text.inset_left);
    text.inset_top = numeric_attribute(Some(properties), "marT").or(text.inset_top);
    text.inset_right = numeric_attribute(Some(properties), "marR").or(text.inset_right);
    text.inset_bottom = numeric_attribute(Some(properties), "marB").or(text.inset_bottom);
}

fn parse_cell_borders(properties: Option<&XmlElement>) -> TableCellBorders {
    let border = |name: &str| {
        properties
            .and_then(|value| value.child(name))
            .and_then(parse_line_element)
    };
    TableCellBorders {
        left: border("lnL"),
        top: border("lnT"),
        right: border("lnR"),
        bottom: border("lnB"),
    }
}

fn span_attribute(element: &XmlElement, name: &str) -> u32 {
    element
        .attribute(name)
        .and_then(|value| value.parse().ok())
        .filter(|value| *value > 0)
        .unwrap_or(1)
}

fn parse_group(
    element: &XmlElement,
    relationships: &[Relationship],
    part: &str,
    budget: &mut ParseBudget<'_>,
    elements: ShapeElements,
    previews: &BTreeMap<String, PictureFill>,
    patterns: bool,
) -> Result<GroupShape, PptxError> {
    budget.charge_shape(part)?;
    let own_fill = element.child("grpSpPr").and_then(parse_fill);
    let mut children = parse_shape_children(
        element,
        relationships,
        part,
        budget,
        elements,
        previews,
        patterns,
    )?;
    if let Some(fill) = own_fill
        .as_ref()
        .filter(|fill| fill.fill_type != GROUP_FILL)
    {
        resolve_group_fill(&mut children, Some(fill));
    }
    Ok(GroupShape {
        base: parse_base(
            element.child("nvGrpSpPr"),
            element
                .child("grpSpPr")
                .and_then(|value| value.child("xfrm")),
        ),
        children,
    })
}

fn parse_base(non_visual: Option<&XmlElement>, transform: Option<&XmlElement>) -> ShapeBase {
    let common = non_visual.and_then(|value| value.child("cNvPr"));
    let placeholder = non_visual
        .and_then(|value| value.child("nvPr"))
        .and_then(|value| value.child("ph"))
        .map(parse_placeholder);
    ShapeBase {
        id: common
            .and_then(|value| value.attribute("id"))
            .and_then(|value| value.parse().ok())
            .unwrap_or_default(),
        name: common
            .and_then(|value| value.attribute("name"))
            .unwrap_or_default()
            .to_owned(),
        title: common
            .and_then(|value| value.attribute("title"))
            .map(str::to_owned),
        description: common
            .and_then(|value| value.attribute("descr"))
            .map(str::to_owned),
        decorative: common.is_some_and(is_decorative),
        hidden: common
            .and_then(|value| value.attribute("hidden"))
            .is_some_and(parse_bool),
        placeholder,
        transform: parse_transform(transform),
    }
}

fn is_decorative(common: &XmlElement) -> bool {
    let Some(extensions) = common.child("extLst") else {
        return false;
    };
    for extension in extensions.children_named("ext") {
        if extension.attribute("uri") != Some("{C183D7F6-B498-43B3-948B-1728B52AA6E4}") {
            continue;
        }
        for decorative in extension.children_named("decorative") {
            if matches!(decorative.attribute("val"), Some("1" | "true")) {
                return true;
            }
        }
    }
    false
}

fn parse_placeholder(element: &XmlElement) -> Placeholder {
    Placeholder {
        placeholder_type: element.attribute("type").map(str::to_owned),
        index: element
            .attribute("idx")
            .and_then(|value| value.parse().ok()),
        orientation: element.attribute("orient").map(str::to_owned),
        size: element.attribute("sz").map(str::to_owned),
    }
}

fn parse_transform(element: Option<&XmlElement>) -> ShapeTransform {
    let Some(element) = element else {
        return ShapeTransform::default();
    };
    let offset = element.child("off");
    let extent = element.child("ext");
    let child_offset = element.child("chOff");
    let child_extent = element.child("chExt");
    ShapeTransform {
        x: numeric_attribute(offset, "x").unwrap_or_default(),
        y: numeric_attribute(offset, "y").unwrap_or_default(),
        width: numeric_attribute(extent, "cx").unwrap_or_default(),
        height: numeric_attribute(extent, "cy").unwrap_or_default(),
        rotation_deg: element
            .attribute("rot")
            .and_then(|value| value.parse::<f64>().ok())
            .filter(|value| value.is_finite())
            .map(|value| value / 60_000.0)
            .unwrap_or_default(),
        flip_h: element.attribute("flipH").is_some_and(parse_bool),
        flip_v: element.attribute("flipV").is_some_and(parse_bool),
        child_x: numeric_attribute(child_offset, "x"),
        child_y: numeric_attribute(child_offset, "y"),
        child_width: numeric_attribute(child_extent, "cx"),
        child_height: numeric_attribute(child_extent, "cy"),
    }
}

fn parse_geometry(properties: Option<&XmlElement>) -> String {
    properties
        .and_then(|value| value.child("prstGeom"))
        .and_then(|value| value.attribute("prst"))
        .map(str::to_owned)
        .or_else(|| {
            properties
                .and_then(|value| value.child("custGeom"))
                .map(|_| "custom".to_owned())
        })
        .unwrap_or_else(|| "rect".to_owned())
}

fn parse_shape_extent(transform: Option<&XmlElement>) -> Option<(f64, f64)> {
    let extent = transform?.child("ext")?;
    let width = numeric_attribute(Some(extent), "cx")?;
    let height = numeric_attribute(Some(extent), "cy")?;
    (width > 0 && height > 0).then_some((width as f64, height as f64))
}

fn parse_custom_shape_extent(transform: Option<&XmlElement>) -> Option<(f64, f64)> {
    let extent = transform?.child("ext")?;
    let width = numeric_attribute(Some(extent), "cx")?;
    let height = numeric_attribute(Some(extent), "cy")?;
    (width >= 0 && height >= 0).then_some((width as f64, height as f64))
}

fn parse_adjust_values(
    properties: Option<&XmlElement>,
    extent: Option<(f64, f64)>,
) -> BTreeMap<String, f64> {
    let Some(adjustment_list) = properties
        .and_then(|value| value.child("prstGeom"))
        .and_then(|value| value.child("avLst"))
    else {
        return BTreeMap::new();
    };
    let mut values = extent.map(standard_guide_values).unwrap_or_default();
    let mut adjustments = BTreeMap::new();
    for guide in adjustment_list
        .child_elements()
        .filter(|value| value.local_name() == "gd")
    {
        let (Some(name), Some(formula)) = (guide.attribute("name"), guide.attribute("fmla")) else {
            continue;
        };
        let Some(value) = evaluate_guide_formula(formula, &values) else {
            continue;
        };
        values.insert(name.to_owned(), value);
        let denominator = if value.extent_power == 0.0 {
            ADJUSTMENT_SCALE
        } else {
            let Some((width, height)) = extent else {
                continue;
            };
            fmath::pow(width.min(height), value.extent_power)
        };
        let adjustment = value.value / denominator;
        if adjustment.is_finite() {
            adjustments.insert(name.to_owned(), adjustment);
        }
    }
    adjustments
}

pub(crate) fn standard_guide_values((width, height): (f64, f64)) -> BTreeMap<String, GuideValue> {
    let short = width.min(height);
    let long = width.max(height);
    let mut values = BTreeMap::from([
        ("w".to_owned(), GuideValue::extent(width)),
        ("h".to_owned(), GuideValue::extent(height)),
        ("ss".to_owned(), GuideValue::extent(short)),
        ("ls".to_owned(), GuideValue::extent(long)),
        ("hc".to_owned(), GuideValue::extent(width / 2.0)),
        ("vc".to_owned(), GuideValue::extent(height / 2.0)),
        ("l".to_owned(), GuideValue::extent(0.0)),
        ("t".to_owned(), GuideValue::extent(0.0)),
        ("r".to_owned(), GuideValue::extent(width)),
        ("b".to_owned(), GuideValue::extent(height)),
    ]);
    for divisor in [2, 3, 4, 5, 6, 8, 10, 12, 32] {
        values.insert(
            format!("wd{divisor}"),
            GuideValue::extent(width / divisor as f64),
        );
    }
    for divisor in [2, 3, 4, 5, 6, 8] {
        values.insert(
            format!("hd{divisor}"),
            GuideValue::extent(height / divisor as f64),
        );
    }
    for divisor in [2, 4, 6, 8, 16, 32] {
        values.insert(
            format!("ssd{divisor}"),
            GuideValue::extent(short / divisor as f64),
        );
    }
    let circle = 360.0 * ANGLE_UNITS_PER_DEGREE;
    for (name, numerator, denominator) in [
        ("cd2", 1.0, 2.0),
        ("cd4", 1.0, 4.0),
        ("cd8", 1.0, 8.0),
        ("3cd4", 3.0, 4.0),
        ("3cd8", 3.0, 8.0),
        ("5cd8", 5.0, 8.0),
        ("7cd8", 7.0, 8.0),
    ] {
        values.insert(
            name.to_owned(),
            GuideValue::scalar(circle * numerator / denominator),
        );
    }
    values
}

pub(crate) fn evaluate_guide_formula(
    formula: &str,
    values: &BTreeMap<String, GuideValue>,
) -> Option<GuideValue> {
    let mut tokens = formula.split_whitespace();
    let operator = tokens.next()?;
    let operands = tokens
        .map(|token| guide_operand(token, values))
        .collect::<Option<Vec<_>>>()?;
    let result = match (operator, operands.as_slice()) {
        ("val", [x]) => *x,
        ("*/", [x, y, z]) if z.value != 0.0 => GuideValue {
            value: x.value * y.value / z.value,
            extent_power: x.extent_power + y.extent_power - z.extent_power,
        },
        ("+-", [x, y, z]) => GuideValue {
            value: x.value + y.value - z.value,
            extent_power: additive_extent_power(&[*x, *y, *z]),
        },
        ("+/", [x, y, z]) if z.value != 0.0 => GuideValue {
            value: (x.value + y.value) / z.value,
            extent_power: additive_extent_power(&[*x, *y]) - z.extent_power,
        },
        ("?:", [x, y, z]) => {
            if x.value > 0.0 {
                *y
            } else {
                *z
            }
        }
        ("abs", [x]) => GuideValue {
            value: x.value.abs(),
            ..*x
        },
        ("at2", [x, y]) => {
            GuideValue::scalar(fmath::atan2(y.value, x.value).to_degrees() * ANGLE_UNITS_PER_DEGREE)
        }
        ("cat2", [x, y, z]) => GuideValue {
            value: x.value * fmath::cos(fmath::atan2(z.value, y.value)),
            ..*x
        },
        ("cos", [x, y]) => GuideValue {
            value: x.value * fmath::cos((y.value / ANGLE_UNITS_PER_DEGREE).to_radians()),
            ..*x
        },
        ("max", [x, y]) => {
            if x.value >= y.value {
                *x
            } else {
                *y
            }
        }
        ("min", [x, y]) => {
            if x.value <= y.value {
                *x
            } else {
                *y
            }
        }
        ("mod", [x, y, z]) => GuideValue {
            value: fmath::hypot(fmath::hypot(x.value, y.value), z.value),
            extent_power: additive_extent_power(&[*x, *y, *z]),
        },
        ("pin", [x, y, z]) => {
            if y.value < x.value {
                *x
            } else if y.value > z.value {
                *z
            } else {
                *y
            }
        }
        ("sat2", [x, y, z]) => GuideValue {
            value: x.value * fmath::sin(fmath::atan2(z.value, y.value)),
            ..*x
        },
        ("sin", [x, y]) => GuideValue {
            value: x.value * fmath::sin((y.value / ANGLE_UNITS_PER_DEGREE).to_radians()),
            ..*x
        },
        ("sqrt", [x]) if x.value >= 0.0 => GuideValue {
            value: x.value.sqrt(),
            extent_power: x.extent_power / 2.0,
        },
        ("tan", [x, y]) => GuideValue {
            value: x.value * fmath::tan((y.value / ANGLE_UNITS_PER_DEGREE).to_radians()),
            ..*x
        },
        _ => return None,
    };
    result.value.is_finite().then_some(result)
}

fn additive_extent_power(values: &[GuideValue]) -> f64 {
    values
        .iter()
        .find_map(|value| (value.extent_power != 0.0).then_some(value.extent_power))
        .unwrap_or_default()
}

pub(crate) fn guide_operand(
    token: &str,
    values: &BTreeMap<String, GuideValue>,
) -> Option<GuideValue> {
    token
        .parse::<f64>()
        .ok()
        .filter(|value| value.is_finite())
        .map(GuideValue::scalar)
        .or_else(|| values.get(token).copied())
}

fn parse_background(element: &XmlElement) -> Option<ShapeFill> {
    if let Some(properties) = element.child("bgPr") {
        return parse_pattern_capable_fill(properties).filter(|fill| fill.fill_type != GROUP_FILL);
    }
    element.child("bgRef").map(|reference| ShapeFill {
        fill_type: "theme".to_owned(),
        color: parse_color_container(reference),
        gradient: None,
        pattern: None,
    })
}

/// Parses an `a:fillRef`, `a:lnRef`, `a:effectRef` or `p:bgRef`: the theme
/// list index plus the colour that replaces the list entry's placeholder.
pub(crate) fn parse_style_reference(element: &XmlElement) -> StyleReference {
    StyleReference {
        index: element
            .attribute("idx")
            .and_then(|value| value.parse().ok())
            .unwrap_or_default(),
        color: parse_color_container(element),
    }
}

/// Parses theme references and explicit fill barriers.
fn parse_shape_style(
    element: Option<&XmlElement>,
    properties: Option<&XmlElement>,
    has_pattern: bool,
) -> Option<ShapeStyle> {
    let reference = |name| {
        element
            .and_then(|element| element.child(name))
            .map(parse_style_reference)
    };
    let unsupported = |element: Option<&XmlElement>, allowed: &[&str]| {
        element.is_some_and(|element| {
            element
                .child_elements()
                .any(|child| is_fill_element(child) && !allowed.contains(&child.local_name()))
        })
    };
    let line = properties.and_then(|value| value.child("ln"));
    let style = ShapeStyle {
        font_color: element
            .and_then(|value| value.child("fontRef"))
            .and_then(parse_color_container),
        fill: reference("fillRef"),
        line: reference("lnRef"),
        effect: reference("effectRef"),
        fill_disabled: !has_pattern
            && unsupported(
                properties,
                &["solidFill", "gradFill", "blipFill", "noFill", "grpFill"],
            ),
        line_disabled: unsupported(line, &["solidFill", "gradFill"])
            || line.is_some_and(|line| {
                line.child("gradFill").is_some() && parse_outline_gradient(line).is_none()
            }),
    };
    (!style.is_empty()).then_some(style)
}

fn is_fill_element(element: &XmlElement) -> bool {
    matches!(
        element.local_name(),
        "noFill" | "solidFill" | "gradFill" | "blipFill" | "pattFill" | "grpFill"
    )
}

fn parse_fill(element: &XmlElement) -> Option<ShapeFill> {
    element.child_elements().find_map(parse_fill_element)
}

fn parse_pattern_capable_fill(element: &XmlElement) -> Option<ShapeFill> {
    if let Some(fill) = parse_fill(element) {
        return Some(fill);
    }
    let pattern = element.child("pattFill")?;
    Some(ShapeFill {
        pattern: Some(PatternFill {
            preset: pattern.attribute("prst").unwrap_or("pct5").to_owned(),
            fg: pattern.child("fgClr").and_then(parse_color_container)?,
            bg: pattern.child("bgClr").and_then(parse_color_container)?,
        }),
        ..ShapeFill::named("pattern")
    })
}

/// Parses a shape or theme fill.
pub(crate) fn parse_fill_element(element: &XmlElement) -> Option<ShapeFill> {
    match element.local_name() {
        "noFill" => Some(ShapeFill::named("none")),
        "solidFill" => Some(ShapeFill {
            fill_type: "solid".to_owned(),
            color: parse_color_container(element),
            gradient: None,
            pattern: None,
        }),
        "gradFill" => Some(parse_gradient_fill(element)),
        "blipFill" => Some(ShapeFill::named("picture")),
        "grpFill" => Some(ShapeFill::named(GROUP_FILL)),
        _ => None,
    }
}

/// Resolves a stretched shape picture fill.
fn parse_picture_fill(element: &XmlElement, relationships: &[Relationship]) -> Option<PictureFill> {
    let fill = element
        .child_elements()
        .find(|child| is_fill_element(child))?;
    picture_fill_element(fill, relationships)
}

/// Resolves one `a:blipFill`, stretched or tiled, wherever it is declared.
pub(crate) fn picture_fill_element(
    fill: &XmlElement,
    relationships: &[Relationship],
) -> Option<PictureFill> {
    if fill.local_name() != "blipFill" {
        return None;
    }
    let relationship_id = fill
        .child("blip")
        .and_then(|blip| blip_relationship_id(blip, relationships))
        .map(str::to_owned)?;
    Some(PictureFill {
        media_part_path: relationship_target(relationships, &relationship_id),
        relationship_id: Some(relationship_id),
        effects: parse_blip_effects(fill.child("blip")),
        crop: parse_crop(fill.child("srcRect")),
        fill_rect: parse_crop(
            fill.child("stretch")
                .and_then(|value| value.child("fillRect")),
        ),
        tile: fill.child("tile").map(|tile| PictureTile {
            scale_x: tile_scale(tile, "sx"),
            scale_y: tile_scale(tile, "sy"),
        }),
    })
}

/// Marker left by `<a:grpFill/>`, standing until an ancestor group resolves it or the tree
/// root clears it.
const GROUP_FILL: &str = "group";

fn fill_slot(node: &mut ShapeNode) -> Option<&mut Option<ShapeFill>> {
    match node {
        ShapeNode::Shape(shape) => Some(&mut shape.fill),
        ShapeNode::Picture(picture) => Some(&mut picture.fill),
        ShapeNode::GraphicFrame(_) | ShapeNode::Group(_) => None,
    }
}

/// Hands `fill` to every descendant still waiting on `<a:grpFill/>`, or clears the marker when
/// there is no group left to inherit from.
fn resolve_group_fill(children: &mut [ShapeNode], fill: Option<&ShapeFill>) {
    for child in children {
        if let Some(slot) = fill_slot(child)
            && slot
                .as_ref()
                .is_some_and(|current| current.fill_type == GROUP_FILL)
        {
            *slot = fill.cloned();
        }
        if let ShapeNode::Group(group) = child {
            resolve_group_fill(&mut group.children, fill);
        }
    }
}

pub(crate) fn run_gradient_color(element: &XmlElement) -> Option<ColorValue> {
    let mut stops = parse_gradient_fill(element).gradient?.stops;
    stops.sort_by(|left, right| left.position.total_cmp(&right.position));
    stops.into_iter().next().map(|stop| stop.color)
}

fn parse_gradient_fill(element: &XmlElement) -> ShapeFill {
    let linear = element.child("lin");
    let path = element.child("path");
    let gradient_type = match path.and_then(|value| value.attribute("path")) {
        Some("circle") => "radial",
        Some("rect") => "rectangular",
        Some(_) => "path",
        None => "linear",
    };
    let stops = element
        .child("gsLst")
        .into_iter()
        .flat_map(|list| list.children_named("gs"))
        .filter_map(|stop| {
            Some(GradientStop {
                position: stop
                    .attribute("pos")?
                    .parse::<f64>()
                    .ok()
                    .filter(|value| value.is_finite() && (0.0..=100_000.0).contains(value))?,
                color: parse_color_container(stop)?,
            })
        })
        .collect();
    ShapeFill {
        fill_type: "gradient".to_owned(),
        color: None,
        gradient: Some(GradientFill {
            gradient_type: gradient_type.to_owned(),
            angle: linear
                .and_then(|value| value.attribute("ang"))
                .and_then(|value| value.parse::<f64>().ok())
                .filter(|value| value.is_finite())
                .map(|value| value / 60_000.0),
            stops,
        }),
        pattern: None,
    }
}

fn parse_outline(element: &XmlElement) -> Option<ShapeOutline> {
    let line = element.child("ln")?;
    if line.child("noFill").is_some() {
        return None;
    }
    parse_outline_element(line)
}

pub(crate) fn parse_outline_element(line: &XmlElement) -> Option<ShapeOutline> {
    if line.local_name() != "ln" {
        return None;
    }
    parse_line_element(line)
}

/// Reads a line whatever it is named, for `a:lnL`-style table cell borders.
fn parse_line_element(line: &XmlElement) -> Option<ShapeOutline> {
    if line.child("noFill").is_some() {
        return Some(ShapeOutline::default());
    }
    Some(ShapeOutline {
        width: line.attribute("w").and_then(|value| value.parse().ok()),
        color: line.child("solidFill").and_then(parse_color_container),
        gradient: parse_outline_gradient(line),
        style: line
            .child("prstDash")
            .and_then(|value| value.attribute("val"))
            .map(str::to_owned),
        cap: line.attribute("cap").map(str::to_owned),
        join: line
            .child_elements()
            .find(|value| matches!(value.local_name(), "round" | "bevel" | "miter"))
            .map(|value| value.local_name().to_owned()),
        head_end: line.child("headEnd").map(parse_line_end),
        tail_end: line.child("tailEnd").map(parse_line_end),
    })
}

pub(crate) fn parse_effects(element: &XmlElement) -> Option<ShapeEffects> {
    let list = element.child("effectLst")?;
    let Some(shadow) = list.child("outerShdw") else {
        return Some(ShapeEffects::default());
    };
    Some(ShapeEffects {
        outer_shadow: Some(OuterShadow {
            color: parse_color_container(shadow),
            blur_radius: numeric_attribute(Some(shadow), "blurRad")
                .unwrap_or_default()
                .max(0),
            distance: numeric_attribute(Some(shadow), "dist")
                .unwrap_or_default()
                .max(0),
            direction: numeric_attribute(Some(shadow), "dir").unwrap_or_default(),
            rotate_with_shape: shadow
                .attribute("rotWithShape")
                .is_none_or(|value| value != "0" && value != "false"),
            scale_x: shadow_scale(shadow, "sx"),
            scale_y: shadow_scale(shadow, "sy"),
            alignment: shadow
                .attribute("algn")
                .filter(|value| RECT_ALIGNMENTS.contains(value))
                .unwrap_or("b")
                .to_owned(),
        }),
    })
}

/// `ST_RectAlignment`, the anchor a scaled shadow keeps.
const RECT_ALIGNMENTS: [&str; 9] = ["tl", "t", "tr", "l", "ctr", "r", "bl", "b", "br"];

/// `sx`/`sy`, which are thousandths of a percent and may legitimately exceed 100%.
fn shadow_scale(shadow: &XmlElement, name: &str) -> f64 {
    shadow
        .attribute(name)
        .and_then(|value| value.parse::<i32>().ok())
        .map(|value| f64::from(value) / 100_000.0)
        .unwrap_or(1.0)
}

fn parse_outline_gradient(line: &XmlElement) -> Option<GradientFill> {
    line.child("gradFill")
        .and_then(|fill| parse_gradient_fill(fill).gradient)
        .filter(|gradient| !gradient.stops.is_empty())
}

fn parse_line_end(element: &XmlElement) -> LineEnd {
    LineEnd {
        end_type: element.attribute("type").unwrap_or("none").to_owned(),
        width: element.attribute("w").map(str::to_owned),
        length: element.attribute("len").map(str::to_owned),
    }
}

pub(crate) fn parse_color_container(element: &XmlElement) -> Option<ColorValue> {
    element.child_elements().find_map(parse_color_element)
}

fn parse_color_element(color: &XmlElement) -> Option<ColorValue> {
    let mut parsed = match color.local_name() {
        "srgbClr" => ColorValue {
            rgb: color.attribute("val").map(str::to_owned),
            ..ColorValue::default()
        },
        "schemeClr" => ColorValue {
            theme_color: color.attribute("val").map(normalize_scheme_color),
            ..ColorValue::default()
        },
        "sysClr" => ColorValue {
            rgb: system_color_value(color).map(str::to_owned),
            ..ColorValue::default()
        },
        "prstClr" => ColorValue {
            rgb: color
                .attribute("val")
                .and_then(preset_color)
                .map(str::to_owned),
            ..ColorValue::default()
        },
        _ => return None,
    };
    parsed.transforms = color
        .child_elements()
        .filter_map(|child| {
            ooxml_drawingml::ColorTransform::from_xml(child.local_name(), child.attribute("val"))
        })
        .collect();
    Some(parsed)
}

fn normalize_scheme_color(value: &str) -> String {
    match value {
        "tx1" => "text1",
        "tx2" => "text2",
        "bg1" => "background1",
        "bg2" => "background2",
        value => value,
    }
    .to_owned()
}

fn preset_color(value: &str) -> Option<&'static str> {
    match value {
        "black" => Some("000000"),
        "white" => Some("FFFFFF"),
        "red" => Some("FF0000"),
        "green" => Some("008000"),
        "blue" => Some("0000FF"),
        "yellow" => Some("FFFF00"),
        "cyan" => Some("00FFFF"),
        "magenta" => Some("FF00FF"),
        _ => None,
    }
}

fn parse_crop(element: Option<&XmlElement>) -> PictureCrop {
    let Some(element) = element else {
        return PictureCrop::default();
    };
    PictureCrop {
        left: integer_attribute(element, "l").unwrap_or_default(),
        top: integer_attribute(element, "t").unwrap_or_default(),
        right: integer_attribute(element, "r").unwrap_or_default(),
        bottom: integer_attribute(element, "b").unwrap_or_default(),
    }
}

pub(crate) fn parse_text_body(
    element: &XmlElement,
    part: &str,
    budget: &mut ParseBudget<'_>,
) -> Result<TextBody, PptxError> {
    let mut body = parse_text_body_raw(element, part, budget)?;
    normalize_text_columns(&mut body, 1);
    Ok(body)
}

pub(crate) fn normalize_text_columns(body: &mut TextBody, inherited_columns: u8) {
    if body.num_col == Some(1) && inherited_columns <= 1 {
        body.num_col = None;
    }
    if body.num_col.unwrap_or(inherited_columns) <= 1 && inherited_columns <= 1 {
        if body.spc_col == Some(0) {
            body.spc_col = None;
        }
        if body.rtl_col == Some(false) {
            body.rtl_col = None;
        }
    }
}

fn parse_text_body_raw(
    element: &XmlElement,
    part: &str,
    budget: &mut ParseBudget<'_>,
) -> Result<TextBody, PptxError> {
    let body_properties = element.child("bodyPr");
    let mut paragraphs = Vec::new();
    for paragraph in element.children_named("p") {
        budget.charge_paragraph(part)?;
        paragraphs.push(parse_text_paragraph(paragraph, part, budget)?);
    }
    Ok(TextBody {
        anchor: body_properties
            .and_then(|value| value.attribute("anchor"))
            .map(str::to_owned),
        vertical: body_properties
            .and_then(|value| value.attribute("vert"))
            .map(str::to_owned),
        num_col: numeric_attribute(body_properties, "numCol")
            .filter(|value| (1..=16).contains(value))
            .map(|value| value as u8),
        spc_col: numeric_attribute(body_properties, "spcCol").filter(|value| *value >= 0),
        rtl_col: body_properties
            .and_then(|value| value.attribute("rtlCol"))
            .map(parse_bool),
        compat_line_spacing: body_properties
            .and_then(|value| value.attribute("compatLnSpc"))
            .map(parse_bool),
        space_first_last_para: body_properties
            .and_then(|value| value.attribute("spcFirstLastPara"))
            .map(parse_bool),
        autofit: body_properties.and_then(parse_text_autofit),
        wrap: body_properties
            .and_then(|value| value.attribute("wrap"))
            .map(|value| value != "none"),
        vertical_overflow: parse_text_overflow(body_properties, "vertOverflow"),
        horizontal_overflow: parse_text_overflow(body_properties, "horzOverflow"),
        inset_left: numeric_attribute(body_properties, "lIns"),
        inset_top: numeric_attribute(body_properties, "tIns"),
        inset_right: numeric_attribute(body_properties, "rIns"),
        inset_bottom: numeric_attribute(body_properties, "bIns"),
        list_style: parse_style_levels(element.child("lstStyle")),
        default_list_style: element
            .child("lstStyle")
            .and_then(|style| style.child("defPPr"))
            .map(|properties| Box::new(parse_paragraph_properties(Some(properties)))),
        paragraphs,
    })
}

fn parse_text_overflow(body: Option<&XmlElement>, name: &str) -> Option<crate::TextOverflow> {
    match body?.attribute(name)? {
        "overflow" => Some(crate::TextOverflow::Overflow),
        "clip" => Some(crate::TextOverflow::Clip),
        "ellipsis" => Some(crate::TextOverflow::Ellipsis),
        _ => None,
    }
}

fn parse_text_autofit(body_properties: &XmlElement) -> Option<TextAutofit> {
    if body_properties.child("noAutofit").is_some() {
        return Some(TextAutofit::None);
    }
    if body_properties.child("spAutoFit").is_some() {
        return Some(TextAutofit::Shape);
    }
    body_properties
        .child("normAutofit")
        .map(|autofit| TextAutofit::Normal {
            font_scale: percentage_attribute(autofit, "fontScale"),
            line_space_reduction: percentage_attribute(autofit, "lnSpcReduction"),
        })
}

fn percentage_attribute(element: &XmlElement, name: &str) -> Option<f64> {
    element
        .attribute(name)?
        .parse::<f64>()
        .ok()
        .filter(|value| value.is_finite() && (0.0..=100_000.0).contains(value))
        .map(|value| value / 100_000.0)
}

/// Reads a signed `ST_FixedPercentage` attribute as a fraction.
fn fixed_percentage_attribute(element: &XmlElement, name: &str) -> Option<f64> {
    element
        .attribute(name)?
        .parse::<f64>()
        .ok()
        .filter(|value| value.is_finite())
        .map(|value| (value / 100_000.0).clamp(-1.0, 1.0))
}

fn parse_text_paragraph(
    element: &XmlElement,
    part: &str,
    budget: &mut ParseBudget<'_>,
) -> Result<TextParagraph, PptxError> {
    let mut runs = Vec::new();
    for child in element.child_elements() {
        match child.local_name() {
            "r" | "fld" => {
                budget.charge_run(part)?;
                runs.push(parse_text_run(child));
            }
            "br" => {
                budget.charge_run(part)?;
                runs.push(TextRun {
                    text: "\n".to_owned(),
                    properties: parse_run_properties(child.child("rPr")),
                    field_id: None,
                    field_type: None,
                    line_break: true,
                });
            }
            _ => {}
        }
    }
    Ok(TextParagraph {
        properties: parse_paragraph_properties(element.child("pPr")),
        runs,
        end_properties: element
            .child("endParaRPr")
            .map(|value| parse_run_properties(Some(value))),
    })
}

pub fn text_paragraph_properties(xml: &str) -> Result<ParagraphProperties, PptxError> {
    Ok(paragraph_without_runs(xml)?.properties)
}

/// Reads a stored `a:p` without its runs.
#[doc(hidden)]
pub fn paragraph_without_runs(xml: &str) -> Result<TextParagraph, PptxError> {
    let limits = crate::xml::ParseLimits::default();
    let mut budget = ParseBudget::new(&limits);
    let paragraph = crate::xml::parse_xml(xml.as_bytes(), "paragraph", &mut budget)?;
    Ok(TextParagraph {
        properties: parse_paragraph_properties(paragraph.child("pPr")),
        runs: Vec::new(),
        end_properties: paragraph
            .child("endParaRPr")
            .map(|value| parse_run_properties(Some(value))),
    })
}

pub(crate) fn parse_paragraph_properties(element: Option<&XmlElement>) -> ParagraphProperties {
    let Some(element) = element else {
        return ParagraphProperties::default();
    };
    let bullet = if element.child("buNone").is_some() {
        Some(Bullet::None)
    } else if let Some(character) = element.child("buChar") {
        character.attribute("char").map(|value| Bullet::Character {
            value: value.to_owned(),
        })
    } else {
        element.child("buAutoNum").map(|value| Bullet::AutoNumber {
            scheme: value.attribute("type").unwrap_or("arabicPeriod").to_owned(),
            start_at: value
                .attribute("startAt")
                .and_then(|value| value.parse().ok())
                .unwrap_or(1),
            restart: value.attribute("startAt").is_some(),
        })
    };
    ParagraphProperties {
        alignment: element.attribute("algn").map(str::to_owned),
        level: element
            .attribute("lvl")
            .and_then(|value| value.parse().ok())
            .unwrap_or_default(),
        margin_left: numeric_attribute(Some(element), "marL"),
        margin_right: numeric_attribute(Some(element), "marR"),
        indent: numeric_attribute(Some(element), "indent"),
        bullet,
        line_spacing: element.child("lnSpc").and_then(parse_text_spacing),
        space_before: element.child("spcBef").and_then(parse_text_spacing),
        space_after: element.child("spcAft").and_then(parse_text_spacing),
        bullet_font: if element.child("buFontTx").is_some() {
            Some(BulletFont::FollowText)
        } else {
            element
                .child("buFont")
                .and_then(|font| font.attribute("typeface"))
                .map(|font| BulletFont::Typeface(font.to_owned()))
        },
        bullet_color: if element.child("buClrTx").is_some() {
            Some(BulletColor::FollowText)
        } else {
            element
                .child("buClr")
                .and_then(parse_color_container)
                .map(BulletColor::Color)
        },
        bullet_size: if element.child("buSzTx").is_some() {
            Some(BulletSize::FollowText)
        } else if let Some(size) = element.child("buSzPct") {
            percentage_attribute(size, "val")
                .filter(|size| (0.25..=4.0).contains(size))
                .map(BulletSize::Percent)
        } else {
            numeric_attribute(element.child("buSzPts"), "val")
                .filter(|size| (100..=400_000).contains(size))
                .map(|size| BulletSize::Points(size as f64 / 100.0))
        },
        default_tab_size: numeric_attribute(Some(element), "defTabSz").filter(|size| *size > 0),
        tab_stops: element.child("tabLst").map(parse_tab_stops),
        rtl: match element.attribute("rtl") {
            Some("1" | "true") => Some(true),
            Some("0" | "false") => Some(false),
            _ => None,
        },
        default_run: element
            .child("defRPr")
            .map(|value| parse_run_properties(Some(value))),
    }
}

/// `a:tabLst` positions in EMU, ascending. Only left stops are kept: the
/// renderer advances to a position, so a centre, right or decimal stop would
/// be placed as if it were left, and falling back to the default pitch is the
/// smaller error. Negatives and duplicates drop, then the list is capped, so a
/// hostile file cannot grow it and repeats cannot spend the allowance.
fn parse_tab_stops(list: &XmlElement) -> Vec<i64> {
    let mut stops = list
        .children_named("tab")
        .filter(|tab| matches!(tab.attribute("algn"), None | Some("l")))
        .filter_map(|tab| numeric_attribute(Some(tab), "pos"))
        .filter(|position| *position >= 0)
        .collect::<Vec<_>>();
    stops.sort_unstable();
    stops.dedup();
    stops.truncate(MAX_TAB_STOPS);
    stops
}

fn parse_text_spacing(element: &XmlElement) -> Option<LineSpacing> {
    if let Some(percent) = element.child("spcPct") {
        let raw = percent.attribute("val")?;
        let (raw, divisor) = raw
            .strip_suffix('%')
            .map_or((raw, 100_000.0), |value| (value, 100.0));
        return raw
            .parse::<f64>()
            .ok()
            .map(|value| value / divisor)
            .filter(|value| value.is_finite() && (0.0..=132.0).contains(value))
            .map(|value| LineSpacing::Percent { value });
    }
    numeric_attribute(element.child("spcPts"), "val")
        .filter(|value| (0..=158_400).contains(value))
        .map(|value| LineSpacing::Points {
            value: value as f64 / 100.0,
        })
}

fn parse_text_run(element: &XmlElement) -> TextRun {
    TextRun {
        text: element
            .child("t")
            .map(XmlElement::text_content)
            .unwrap_or_default(),
        properties: parse_run_properties(element.child("rPr")),
        field_id: (element.local_name() == "fld")
            .then(|| element.attribute("id").map(str::to_owned))
            .flatten(),
        field_type: (element.local_name() == "fld")
            .then(|| element.attribute("type").map(str::to_owned))
            .flatten(),
        line_break: false,
    }
}

pub(crate) fn parse_run_properties(element: Option<&XmlElement>) -> RunProperties {
    let Some(element) = element else {
        return RunProperties::default();
    };
    let link = element.child("hlinkClick");
    RunProperties {
        font_size_pt: element
            .attribute("sz")
            .and_then(|value| value.parse::<f64>().ok())
            .filter(|value| value.is_finite())
            .map(|value| value / 100.0),
        spacing_pt: element
            .attribute("spc")
            .and_then(|value| value.parse::<i32>().ok())
            .filter(|value| {
                (-MAX_TEXT_SPACING_HUNDREDTHS..=MAX_TEXT_SPACING_HUNDREDTHS).contains(value)
            })
            .map(|value| f64::from(value) / 100.0),
        baseline_pct: element
            .attribute("baseline")
            .and_then(|value| value.parse::<i32>().ok())
            .map(|value| f64::from(value) / 1000.0),
        kern_pt: element
            .attribute("kern")
            .and_then(|value| value.parse::<i32>().ok())
            .filter(|value| (0..=400_000).contains(value))
            .map(|value| f64::from(value) / 100.0),
        bold: element.attribute("b").map(parse_bool),
        italic: element.attribute("i").map(parse_bool),
        underline: element.attribute("u").map(str::to_owned),
        strike: element.attribute("strike").map(str::to_owned),
        caps: element.attribute("cap").and_then(TextCaps::from_attribute),
        font_family: element
            .child("latin")
            .and_then(|value| value.attribute("typeface"))
            .map(str::to_owned),
        east_asian_font_family: element
            .child("ea")
            .and_then(|value| value.attribute("typeface"))
            .map(str::to_owned),
        color: element
            .child("solidFill")
            .and_then(parse_color_container)
            .or_else(|| run_gradient_color(element.child("gradFill")?)),
        language: element.attribute("lang").map(str::to_owned),
        hyperlink_relationship_id: link
            .and_then(|value| {
                value
                    .attribute("r:id")
                    .or_else(|| value.attribute_local("id"))
            })
            .map(str::to_owned),
        hyperlink_action: link
            .and_then(|value| value.attribute("action"))
            .map(str::to_owned),
        hyperlink_text_color: link.map(|link| {
            link.child("extLst").is_some_and(|list| {
                list.child_elements()
                    .filter_map(|extension| extension.child("hlinkClr"))
                    .any(|color| color.attribute("val") == Some("tx"))
            })
        }),
        underline_no_fill: element
            .child("uFill")
            .is_some_and(|fill| fill.child("noFill").is_some()),
        effects: parse_effects(element),
    }
}

/// The `ppt/diagrams/drawing#.xml` beside the data part a SmartArt frame names,
/// or the data part itself when the slide omits the drawing relationship.
fn diagram_drawing_target(relationships: &[Relationship], data_id: &str) -> Option<String> {
    let data = relationship_target(relationships, data_id)?;
    let stem = data
        .rsplit_once('/')
        .map_or(data.as_str(), |(_, name)| name)
        .trim_start_matches("data")
        .to_owned();
    relationships
        .iter()
        .filter(|relationship| relationship.has_type("/diagramDrawing"))
        .find_map(|relationship| {
            let target = relationship.resolved_target.clone()?;
            let name = target
                .rsplit_once('/')
                .map_or(target.as_str(), |(_, name)| name);
            name.trim_start_matches("drawing")
                .eq(&stem)
                .then_some(target)
        })
        .or(Some(data))
}

/// `a:tile/@sx` as a fraction; an absent or unusable one leaves the picture at
/// its own size.
fn tile_scale(tile: &XmlElement, name: &str) -> f64 {
    tile.attribute(name)
        .and_then(|value| value.trim().parse::<f64>().ok())
        .map(|value| value / 100_000.0)
        .filter(|value| value.is_finite() && *value > 0.0 && *value <= 100.0)
        .unwrap_or(1.0)
}

fn relationship_target(relationships: &[Relationship], id: &str) -> Option<String> {
    relationships
        .iter()
        .find(|relationship| relationship.id == id)
        .and_then(|relationship| relationship.resolved_target.clone())
}

pub(crate) fn numeric_attribute(element: Option<&XmlElement>, name: &str) -> Option<i64> {
    let value = element?.attribute(name)?.parse::<i64>().ok()?;
    (value.unsigned_abs() <= MAX_SAFE_EMU as u64).then_some(value)
}

fn integer_attribute(element: &XmlElement, name: &str) -> Option<i32> {
    element.attribute(name)?.parse().ok()
}

pub(crate) fn parse_bool(value: &str) -> bool {
    matches!(value, "1" | "true" | "on")
}

#[cfg(test)]
mod tests {
    use super::*;
    use crate::ParseLimits;
    use crate::xml::parse_xml;
    use ooxml_drawingml::{ColorTransform, GeometryPathCommand};

    #[test]
    fn legacy_color_json_keeps_its_resolution_and_serialized_shape() {
        let source = serde_json::json!({
            "rgb": "204060",
            "themeTint": "80",
            "alpha": 0.5,
        });
        let color: ColorValue = serde_json::from_value(source.clone()).unwrap();
        assert!(color.transforms.is_empty());
        assert_eq!(serde_json::to_value(&color).unwrap(), source);
        assert_eq!(
            ooxml_drawingml::resolve_color_value_to_rgba_hex(Some(&color), None).as_deref(),
            Some("#8F9FAF80")
        );
    }

    #[test]
    fn malformed_legacy_transforms_do_not_change_the_color() {
        for (name, minimum, maximum) in [
            ("tint", 0, 100_000),
            ("shade", 0, 100_000),
            ("lumMod", 0, 1_000_000),
            ("lumOff", -1_000_000, 1_000_000),
            ("satMod", 0, 1_000_000),
            ("alpha", 0, 1_000_000),
        ] {
            for value in [minimum - 1, maximum + 1] {
                let xml =
                    format!(r#"<a:srgbClr val="4472C4"><a:{name} val="{value}"/></a:srgbClr>"#);
                let limits = ParseLimits::default();
                let root =
                    parse_xml(xml.as_bytes(), "color.xml", &mut ParseBudget::new(&limits)).unwrap();
                let color = parse_color_element(&root).unwrap();
                assert!(color.transforms.is_empty(), "{xml}");
                assert_eq!(
                    ooxml_drawingml::resolve_color_value_to_rgba_hex(Some(&color), None).as_deref(),
                    Some("#4472C4FF"),
                    "{xml}"
                );
            }
        }
    }

    #[test]
    fn drawingml_palette_colors_match_reference_values() {
        for (rgb, modifiers, expected) in [
            ("4472C4", r#"<a:tint val="40000"/>"#, "#CFD5EA"),
            ("4472C4", r#"<a:tint val="20000"/>"#, "#E9EBF5"),
            ("4F81BD", r#"<a:tint val="60000"/>"#, "#B2C1DB"),
            ("000000", r#"<a:tint val="50000"/>"#, "#BCBCBC"),
            ("4472C4", r#"<a:shade val="50000"/>"#, "#2F528F"),
            ("4F81BD", r#"<a:shade val="50000"/>"#, "#385D8A"),
            (
                "4472C4",
                r#"<a:lumMod val="60000"/><a:lumOff val="40000"/>"#,
                "#8FAADC",
            ),
            ("4472C4", r#"<a:lumMod val="75000"/>"#, "#2F5597"),
            ("FF0000", r#"<a:lumOff val="-25000"/>"#, "#800000"),
            (
                "4472C4",
                r#"<a:lumMod val="75000"/><a:lumOff val="-25000"/>"#,
                "#111E36",
            ),
            ("6254E7", r#"<a:tint val="50000"/>"#, "#C5C3F3"),
        ] {
            let xml = format!(r#"<a:srgbClr val="{rgb}">{modifiers}</a:srgbClr>"#);
            let limits = ParseLimits::default();
            let root =
                parse_xml(xml.as_bytes(), "color.xml", &mut ParseBudget::new(&limits)).unwrap();
            let color = parse_color_element(&root).unwrap();
            assert_eq!(
                ooxml_drawingml::resolve_color_value_to_hex(Some(&color)).as_deref(),
                Some(expected),
                "{xml}"
            );
        }
    }

    #[test]
    fn drawingml_color_transforms_follow_document_order() {
        for (modifiers, expected) in [
            (r#"<a:tint val="50000"/><a:lumMod val="50000"/>"#, "#3F5493"),
            (r#"<a:lumMod val="50000"/><a:tint val="50000"/>"#, "#BDBFC6"),
            (r#"<a:shade val="50000"/><a:shade val="50000"/>"#, "#203A68"),
        ] {
            let xml = format!(r#"<a:srgbClr val="4472C4">{modifiers}</a:srgbClr>"#);
            let limits = ParseLimits::default();
            let root =
                parse_xml(xml.as_bytes(), "color.xml", &mut ParseBudget::new(&limits)).unwrap();
            let color = parse_color_element(&root).unwrap();
            assert_eq!(
                ooxml_drawingml::resolve_color_value_to_hex(Some(&color)).as_deref(),
                Some(expected),
                "{xml}"
            );
        }
    }

    #[test]
    fn a_kern_threshold_reads_in_points_within_the_schema_range() {
        let limits = ParseLimits::default();
        let kern = |attribute: &str| {
            let xml = format!(r#"<a:rPr {attribute}/>"#);
            let root = parse_xml(
                xml.as_bytes(),
                "ppt/slides/slide1.xml",
                &mut ParseBudget::new(&limits),
            )
            .unwrap();
            parse_run_properties(Some(&root)).kern_pt
        };
        assert_eq!(kern(r#"kern="1200""#), Some(12.0));
        assert_eq!(kern(r#"kern="0""#), Some(0.0));
        assert_eq!(kern(r#"kern="-100""#), None);
        assert_eq!(kern(r#"kern="400000""#), Some(4_000.0));
        assert_eq!(kern(r#"kern="400001""#), None);
        assert_eq!(kern(r#"sz="1100""#), None);
    }

    #[test]
    fn a_custom_geometry_becomes_a_path_normalised_to_the_shape() {
        let limits = ParseLimits::default();
        let mut budget = ParseBudget::new(&limits);
        let root = parse_xml(
            br#"<p:sld><p:cSld><p:spTree><p:sp><p:nvSpPr><p:cNvPr id="2" name="Freeform"/><p:nvPr/></p:nvSpPr><p:spPr><a:custGeom><a:pathLst><a:path w="200" h="100"><a:moveTo><a:pt x="0" y="0"/></a:moveTo><a:lnTo><a:pt x="200" y="50"/></a:lnTo><a:cubicBezTo><a:pt x="150" y="100"/><a:pt x="50" y="100"/><a:pt x="0" y="50"/></a:cubicBezTo><a:close/></a:path></a:pathLst></a:custGeom></p:spPr></p:sp><p:sp><p:nvSpPr><p:cNvPr id="3" name="Guided"/><p:nvPr/></p:nvSpPr><p:spPr><a:custGeom><a:gdLst><a:gd name="x1" fmla="*/ w 1 2"/></a:gdLst><a:pathLst><a:path w="10" h="10"><a:moveTo><a:pt x="0" y="0"/></a:moveTo><a:lnTo><a:pt x="x1" y="10"/></a:lnTo></a:path></a:pathLst></a:custGeom></p:spPr></p:sp></p:spTree></p:cSld></p:sld>"#,
            "ppt/slides/slide1.xml",
            &mut budget,
        )
        .unwrap();
        let data = common_slide_data(
            &root,
            &[],
            "ppt/slides/slide1.xml",
            &mut budget,
            ShapeElements::WithConnectors,
        )
        .unwrap();

        let ShapeNode::Shape(freeform) = &data.shapes[0] else {
            panic!("expected a shape");
        };
        assert_eq!(freeform.geometry, "custom");
        let path = &freeform.paths[0].commands;
        assert_eq!(
            path[0],
            GeometryPathCommand::Move { x: 0.0, y: 0.0 },
            "coordinates are fractions of the path box, not raw units"
        );
        assert_eq!(path[1], GeometryPathCommand::Line { x: 1.0, y: 0.5 });
        assert_eq!(
            path[2],
            GeometryPathCommand::Cubic {
                cp1x: 0.75,
                cp1y: 1.0,
                cp2x: 0.25,
                cp2y: 1.0,
                x: 0.0,
                y: 0.5
            }
        );
        assert_eq!(path[3], GeometryPathCommand::Close);

        let ShapeNode::Shape(guided) = &data.shapes[1] else {
            panic!("expected a shape");
        };
        assert_eq!(
            guided.paths[0].commands,
            vec![
                GeometryPathCommand::Move { x: 0.0, y: 0.0 },
                GeometryPathCommand::Line { x: 0.5, y: 1.0 },
            ]
        );
    }

    #[test]
    fn a_blip_fill_on_a_shape_resolves_its_image() {
        let limits = ParseLimits::default();
        let mut budget = ParseBudget::new(&limits);
        let root = parse_xml(
            br#"<p:sld><p:cSld><p:spTree><p:sp><p:nvSpPr><p:cNvPr id="2" name="Filled"/><p:nvPr/></p:nvSpPr><p:spPr><a:prstGeom prst="rect"><a:avLst/></a:prstGeom><a:blipFill><a:blip r:embed="rId7"/><a:srcRect l="10000" b="5000"/><a:stretch><a:fillRect l="-53000"/></a:stretch></a:blipFill></p:spPr></p:sp><p:sp><p:nvSpPr><p:cNvPr id="3" name="Tiled"/><p:nvPr/></p:nvSpPr><p:spPr><a:blipFill><a:blip r:embed="rId7"/><a:tile tx="0" ty="0"/></a:blipFill></p:spPr></p:sp><p:sp><p:nvSpPr><p:cNvPr id="4" name="Solid"/><p:nvPr/></p:nvSpPr><p:spPr><a:solidFill><a:srgbClr val="DC2626"/></a:solidFill></p:spPr></p:sp></p:spTree></p:cSld></p:sld>"#,
            "ppt/slides/slide1.xml",
            &mut budget,
        )
        .unwrap();
        let relationships = [Relationship {
            id: "rId7".to_owned(),
            relationship_type:
                "http://schemas.openxmlformats.org/officeDocument/2006/relationships/image"
                    .to_owned(),
            target: "../media/image1.png".to_owned(),
            target_mode: crate::TargetMode::Internal,
            resolved_target: Some("ppt/media/image1.png".to_owned()),
        }];
        let data = common_slide_data(
            &root,
            &relationships,
            "ppt/slides/slide1.xml",
            &mut budget,
            ShapeElements::WithConnectors,
        )
        .unwrap();

        let ShapeNode::Shape(filled) = &data.shapes[0] else {
            panic!("expected a shape");
        };
        assert_eq!(
            filled.fill.as_ref().map(|fill| fill.fill_type.as_str()),
            Some("picture")
        );
        let picture = filled.picture_fill.as_ref().expect("blip resolves");
        assert_eq!(picture.relationship_id.as_deref(), Some("rId7"));
        assert_eq!(
            picture.media_part_path.as_deref(),
            Some("ppt/media/image1.png")
        );
        assert_eq!(picture.crop.left, 10_000);
        assert_eq!(picture.crop.bottom, 5_000);
        assert_eq!(picture.fill_rect.left, -53_000);

        let ShapeNode::Shape(tiled) = &data.shapes[1] else {
            panic!("expected a shape");
        };
        let tiled = tiled.picture_fill.as_ref().expect("a tile resolves too");
        assert_eq!(
            tiled.tile,
            Some(PictureTile {
                scale_x: 1.0,
                scale_y: 1.0
            })
        );

        let ShapeNode::Shape(solid) = &data.shapes[2] else {
            panic!("expected a shape");
        };
        assert!(solid.picture_fill.is_none());
    }

    #[test]
    fn a_background_blip_fill_keeps_its_blip_effects() {
        let limits = ParseLimits::default();
        let mut budget = ParseBudget::new(&limits);
        let root = parse_xml(
            br#"<p:sld><p:cSld><p:bg><p:bgPr><a:blipFill><a:blip r:embed="rId7"><a:alphaModFix amt="20000"/><a:lum bright="10000" contrast="-20000"/></a:blip><a:stretch><a:fillRect/></a:stretch></a:blipFill><a:effectLst/></p:bgPr></p:bg><p:spTree/></p:cSld></p:sld>"#,
            "ppt/slideMasters/slideMaster1.xml",
            &mut budget,
        )
        .unwrap();
        let data = common_slide_data(
            &root,
            &[image_relationship("rId7", "image1.png")],
            "ppt/slideMasters/slideMaster1.xml",
            &mut budget,
            ShapeElements::WithConnectors,
        )
        .unwrap();
        let picture = data
            .background_picture
            .expect("background picture resolves");
        assert_eq!(
            serde_json::to_value(&*picture).unwrap()["effects"],
            serde_json::json!([
                { "type": "alpha", "amount": 0.2 },
                { "type": "luminance", "brightness": 0.1, "contrast": -0.2 }
            ])
        );
    }

    #[test]
    fn a_shape_blip_fill_keeps_its_blip_effects() {
        let limits = ParseLimits::default();
        let mut budget = ParseBudget::new(&limits);
        let root = parse_xml(
            br#"<p:sld><p:cSld><p:spTree><p:sp><p:nvSpPr><p:cNvPr id="2" name="Filled"/><p:nvPr/></p:nvSpPr><p:spPr><a:blipFill><a:blip r:embed="rId7"><a:alphaModFix amt="20000"/><a:lum/></a:blip><a:tile sx="50000" sy="50000"/></a:blipFill></p:spPr></p:sp></p:spTree></p:cSld></p:sld>"#,
            "ppt/slides/slide1.xml",
            &mut budget,
        )
        .unwrap();
        let data = common_slide_data(
            &root,
            &[image_relationship("rId7", "image1.png")],
            "ppt/slides/slide1.xml",
            &mut budget,
            ShapeElements::WithConnectors,
        )
        .unwrap();
        let ShapeNode::Shape(filled) = &data.shapes[0] else {
            panic!("expected a shape");
        };
        let picture = filled.picture_fill.as_ref().expect("blip resolves");
        assert_eq!(
            picture.tile,
            Some(PictureTile {
                scale_x: 0.5,
                scale_y: 0.5
            })
        );
        assert_eq!(
            serde_json::to_value(&**picture).unwrap()["effects"],
            serde_json::json!([
                { "type": "alpha", "amount": 0.2 },
                { "type": "luminance", "brightness": 0.0, "contrast": 0.0 }
            ])
        );
    }

    #[test]
    fn a_picture_fill_in_alternate_content_reads_the_branch_it_supports() {
        let picture_of = |choice: &str| {
            let xml = format!(
                r#"<p:sld xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main"><p:cSld><p:spTree><p:pic><p:nvPicPr><p:cNvPr id="7" name="Logo"/></p:nvPicPr><mc:AlternateContent><mc:Choice {choice}><p:blipFill><a:blip r:embed="rId3"/><a:stretch><a:fillRect/></a:stretch></p:blipFill></mc:Choice><mc:Fallback><p:blipFill><a:blip r:embed="rId4"/><a:stretch><a:fillRect/></a:stretch></p:blipFill></mc:Fallback></mc:AlternateContent><p:spPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="10" cy="10"/></a:xfrm></p:spPr></p:pic></p:spTree></p:cSld></p:sld>"#
            );
            let limits = ParseLimits::default();
            let mut budget = ParseBudget::new(&limits);
            let root = parse_xml(xml.as_bytes(), "ppt/slides/slide1.xml", &mut budget).unwrap();
            let relationships = [
                image_relationship("rId3", "image1.pdf"),
                image_relationship("rId4", "image2.png"),
            ];
            let data = common_slide_data(
                &root,
                &relationships,
                "ppt/slides/slide1.xml",
                &mut budget,
                ShapeElements::WithConnectors,
            )
            .unwrap();
            let ShapeNode::Picture(picture) = &data.shapes[0] else {
                panic!("expected picture");
            };
            picture.media_part_path.clone()
        };
        assert_eq!(
            picture_of(r#"xmlns:ma="http://schemas.microsoft.com/office/mac/drawingml/2008/main" Requires="ma""#)
                .as_deref(),
            Some("ppt/media/image2.png")
        );
        assert_eq!(
            picture_of(
                r#"xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" Requires="a""#
            )
            .as_deref(),
            Some("ppt/media/image1.pdf")
        );
    }

    fn image_relationship(id: &str, file: &str) -> Relationship {
        Relationship {
            id: id.to_owned(),
            relationship_type:
                "http://schemas.openxmlformats.org/officeDocument/2006/relationships/image"
                    .to_owned(),
            target: format!("../media/{file}"),
            target_mode: crate::TargetMode::Internal,
            resolved_target: Some(format!("ppt/media/{file}")),
        }
    }

    #[test]
    fn a_blip_fill_on_a_shape_resolves_its_svg_extension_image() {
        let limits = ParseLimits::default();
        let mut budget = ParseBudget::new(&limits);
        let root = parse_xml(
            br#"<p:sld><p:cSld><p:spTree><p:sp><p:nvSpPr><p:cNvPr id="2" name="Filled"/><p:nvPr/></p:nvSpPr><p:spPr><a:prstGeom prst="rect"><a:avLst/></a:prstGeom><a:blipFill><a:blip><a:extLst><a:ext uri="{96DAC541-7B7A-43D3-8B79-37D633B846F1}"><asvg:svgBlip xmlns:asvg="http://schemas.microsoft.com/office/drawing/2016/SVG/main" r:embed="rId8"/></a:ext></a:extLst></a:blip><a:stretch><a:fillRect/></a:stretch></a:blipFill></p:spPr></p:sp></p:spTree></p:cSld></p:sld>"#,
            "ppt/slides/slide1.xml",
            &mut budget,
        )
        .unwrap();
        let data = common_slide_data(
            &root,
            &[image_relationship("rId8", "vector.svg")],
            "ppt/slides/slide1.xml",
            &mut budget,
            ShapeElements::WithConnectors,
        )
        .unwrap();
        let ShapeNode::Shape(filled) = &data.shapes[0] else {
            panic!("expected a shape");
        };
        let picture = filled.picture_fill.as_ref().expect("blip resolves");
        assert_eq!(picture.relationship_id.as_deref(), Some("rId8"));
        assert_eq!(
            picture.media_part_path.as_deref(),
            Some("ppt/media/vector.svg")
        );
    }

    #[test]
    fn a_use_bg_fill_shape_records_the_attribute() {
        let limits = ParseLimits::default();
        let mut budget = ParseBudget::new(&limits);
        let root = parse_xml(
            br#"<p:sld><p:cSld><p:spTree><p:sp useBgFill="1"><p:nvSpPr><p:cNvPr id="2" name="Background"/><p:nvPr/></p:nvSpPr><p:spPr><a:prstGeom prst="rect"><a:avLst/></a:prstGeom></p:spPr><p:style><a:lnRef idx="0"><a:schemeClr val="accent1"/></a:lnRef><a:fillRef idx="1"><a:schemeClr val="accent1"/></a:fillRef><a:effectRef idx="0"><a:schemeClr val="accent1"/></a:effectRef><a:fontRef idx="minor"><a:schemeClr val="lt1"/></a:fontRef></p:style></p:sp><p:sp useBgFill="0"><p:nvSpPr><p:cNvPr id="3" name="Plain"/><p:nvPr/></p:nvSpPr><p:spPr/></p:sp><p:sp><p:nvSpPr><p:cNvPr id="4" name="Unmarked"/><p:nvPr/></p:nvSpPr><p:spPr/></p:sp></p:spTree></p:cSld></p:sld>"#,
            "ppt/slides/slide1.xml",
            &mut budget,
        )
        .unwrap();
        let data = common_slide_data(
            &root,
            &[],
            "ppt/slides/slide1.xml",
            &mut budget,
            ShapeElements::WithConnectors,
        )
        .unwrap();
        let values: Vec<serde_json::Value> = data
            .shapes
            .iter()
            .map(|node| {
                let ShapeNode::Shape(shape) = node else {
                    panic!("expected a shape");
                };
                serde_json::to_value(shape).unwrap()
            })
            .collect();
        assert_eq!(values[0]["useBgFill"], serde_json::json!(true));
        assert_eq!(values[1]["useBgFill"], serde_json::Value::Null);
        assert_eq!(values[2]["useBgFill"], serde_json::Value::Null);
    }

    #[test]
    fn a_shape_style_supplies_the_default_text_colour() {
        let limits = ParseLimits::default();
        let mut budget = ParseBudget::new(&limits);
        let root = parse_xml(
            br#"<p:sld><p:cSld><p:spTree><p:sp><p:nvSpPr><p:cNvPr id="2" name="Styled"/><p:nvPr/></p:nvSpPr><p:spPr/><p:style><a:lnRef idx="2"><a:schemeClr val="accent1"/></a:lnRef><a:fillRef idx="1"><a:schemeClr val="accent1"/></a:fillRef><a:effectRef idx="0"><a:schemeClr val="accent1"/></a:effectRef><a:fontRef idx="minor"><a:schemeClr val="lt1"/></a:fontRef></p:style></p:sp><p:sp><p:nvSpPr><p:cNvPr id="3" name="Plain"/><p:nvPr/></p:nvSpPr><p:spPr/></p:sp></p:spTree></p:cSld></p:sld>"#,
            "ppt/slides/slide1.xml",
            &mut budget,
        )
        .unwrap();
        let data = common_slide_data(
            &root,
            &[],
            "ppt/slides/slide1.xml",
            &mut budget,
            ShapeElements::WithConnectors,
        )
        .unwrap();

        let ShapeNode::Shape(styled) = &data.shapes[0] else {
            panic!("expected a shape");
        };
        let color = styled
            .style
            .as_ref()
            .and_then(|style| style.font_color.as_ref())
            .expect("fontRef supplies a colour");
        assert_eq!(color.theme_color.as_deref(), Some("lt1"));

        let ShapeNode::Shape(plain) = &data.shapes[1] else {
            panic!("expected a shape");
        };
        assert!(plain.style.is_none());
    }

    #[test]
    fn a_font_ref_without_a_colour_leaves_the_text_colour_unset() {
        let limits = ParseLimits::default();
        let mut budget = ParseBudget::new(&limits);
        let root = parse_xml(
            br#"<p:sld><p:cSld><p:spTree><p:sp><p:nvSpPr><p:cNvPr id="2" name="Bare"/><p:nvPr/></p:nvSpPr><p:spPr/><p:style><a:lnRef idx="2"><a:schemeClr val="accent1"/></a:lnRef><a:fillRef idx="1"><a:schemeClr val="accent1"/></a:fillRef><a:effectRef idx="0"><a:schemeClr val="accent1"/></a:effectRef><a:fontRef idx="minor"/></p:style></p:sp></p:spTree></p:cSld></p:sld>"#,
            "ppt/slides/slide1.xml",
            &mut budget,
        )
        .unwrap();
        let data = common_slide_data(
            &root,
            &[],
            "ppt/slides/slide1.xml",
            &mut budget,
            ShapeElements::WithConnectors,
        )
        .unwrap();

        let ShapeNode::Shape(shape) = &data.shapes[0] else {
            panic!("expected a shape");
        };
        let style = shape.style.as_ref().unwrap();
        assert!(style.font_color.is_none());
        assert_eq!(style.fill.as_ref().unwrap().index, 1);
        assert_eq!(style.line.as_ref().unwrap().index, 2);
    }

    #[test]
    fn a_connector_parses_as_a_shape_and_keeps_its_place_in_the_tree() {
        let limits = ParseLimits::default();
        let mut budget = ParseBudget::new(&limits);
        let root = parse_xml(
            br#"<p:sld><p:cSld><p:spTree><p:sp><p:nvSpPr><p:cNvPr id="2" name="First"/><p:nvPr/></p:nvSpPr><p:spPr/></p:sp><p:cxnSp><p:nvCxnSpPr><p:cNvPr id="3" name="Straight Connector 2"/><p:cNvCxnSpPr/><p:nvPr/></p:nvCxnSpPr><p:spPr><a:xfrm><a:off x="100" y="200"/><a:ext cx="0" cy="500"/></a:xfrm><a:prstGeom prst="line"><a:avLst/></a:prstGeom><a:ln w="19050"><a:solidFill><a:srgbClr val="FF0000"/></a:solidFill></a:ln></p:spPr></p:cxnSp><p:sp><p:nvSpPr><p:cNvPr id="4" name="Third"/><p:nvPr/></p:nvSpPr><p:spPr/></p:sp></p:spTree></p:cSld></p:sld>"#,
            "ppt/slides/slide1.xml",
            &mut budget,
        )
        .unwrap();
        let data = common_slide_data(
            &root,
            &[],
            "ppt/slides/slide1.xml",
            &mut budget,
            ShapeElements::WithConnectors,
        )
        .unwrap();

        assert_eq!(data.shapes.len(), 3);
        let ShapeNode::Shape(connector) = &data.shapes[1] else {
            panic!("expected the connector to parse as a shape");
        };
        assert_eq!(connector.base.id, 3);
        assert_eq!(connector.base.name, "Straight Connector 2");
        assert_eq!(connector.geometry, "line");
        assert_eq!(connector.base.transform.width, 0);
        assert_eq!(connector.base.transform.height, 500);
        let outline = connector
            .outline
            .as_ref()
            .expect("connector has an outline");
        assert_eq!(
            outline.color.as_ref().unwrap().rgb.as_deref(),
            Some("FF0000")
        );
    }

    #[test]
    fn group_fill_reaches_every_shape_that_asks_for_it() {
        let limits = ParseLimits::default();
        let mut budget = ParseBudget::new(&limits);
        let root = parse_xml(
            br#"<p:sld><p:cSld><p:spTree><p:grpSp><p:nvGrpSpPr><p:cNvPr id="10" name="Outer"/></p:nvGrpSpPr><p:grpSpPr><a:solidFill><a:schemeClr val="accent1"/></a:solidFill></p:grpSpPr><p:sp><p:nvSpPr><p:cNvPr id="11" name="Inherits"/><p:nvPr/></p:nvSpPr><p:spPr><a:grpFill/></p:spPr></p:sp><p:sp><p:nvSpPr><p:cNvPr id="12" name="Explicit none"/><p:nvPr/></p:nvSpPr><p:spPr><a:noFill/></p:spPr></p:sp><p:grpSp><p:nvGrpSpPr><p:cNvPr id="13" name="Middle"/></p:nvGrpSpPr><p:grpSpPr><a:grpFill/></p:grpSpPr><p:sp><p:nvSpPr><p:cNvPr id="14" name="Two levels up"/><p:nvPr/></p:nvSpPr><p:spPr><a:grpFill/></p:spPr></p:sp></p:grpSp><p:grpSp><p:nvGrpSpPr><p:cNvPr id="15" name="Own fill"/></p:nvGrpSpPr><p:grpSpPr><a:solidFill><a:srgbClr val="FF0000"/></a:solidFill></p:grpSpPr><p:sp><p:nvSpPr><p:cNvPr id="16" name="Nearest wins"/><p:nvPr/></p:nvSpPr><p:spPr><a:grpFill/></p:spPr></p:sp></p:grpSp></p:grpSp></p:spTree></p:cSld></p:sld>"#,
            "ppt/slides/slide1.xml",
            &mut budget,
        )
        .unwrap();
        let data = common_slide_data(
            &root,
            &[],
            "ppt/slides/slide1.xml",
            &mut budget,
            ShapeElements::WithConnectors,
        )
        .unwrap();
        let ShapeNode::Group(outer) = &data.shapes[0] else {
            panic!("expected a group");
        };

        let fill_of = |node: &ShapeNode| match node {
            ShapeNode::Shape(shape) => shape.fill.clone(),
            _ => panic!("expected a shape"),
        };

        // A direct child takes the group's own fill.
        let inherited = fill_of(&outer.children[0]).expect("the child should have a fill");
        assert_eq!(inherited.fill_type, "solid");
        assert_eq!(
            inherited.color.as_ref().unwrap().theme_color.as_deref(),
            Some("accent1")
        );

        // An explicit noFill is left alone.
        assert_eq!(fill_of(&outer.children[1]).unwrap().fill_type, "none");

        // A group that inherits passes the fill down to its own children.
        let ShapeNode::Group(middle) = &outer.children[2] else {
            panic!("expected a nested group");
        };
        assert_eq!(fill_of(&middle.children[0]), Some(inherited));

        // The nearest ancestor that declares a fill wins.
        let ShapeNode::Group(own) = &outer.children[3] else {
            panic!("expected a nested group");
        };
        let nearest = fill_of(&own.children[0]).expect("the child should have a fill");
        assert_eq!(
            nearest.color.as_ref().unwrap().rgb.as_deref(),
            Some("FF0000")
        );
    }

    #[test]
    fn a_group_fill_with_no_group_to_inherit_from_is_no_fill() {
        let limits = ParseLimits::default();
        let mut budget = ParseBudget::new(&limits);
        let root = parse_xml(
            br#"<p:sld><p:cSld><p:bg><p:bgPr><a:grpFill/></p:bgPr></p:bg><p:spTree><p:sp><p:nvSpPr><p:cNvPr id="2" name="Title"/><p:nvPr><p:ph type="title"/></p:nvPr></p:nvSpPr><p:spPr><a:grpFill/></p:spPr></p:sp><p:grpSp><p:nvGrpSpPr><p:cNvPr id="3" name="Unfilled"/></p:nvGrpSpPr><p:grpSpPr><a:grpFill/></p:grpSpPr><p:pic><p:nvPicPr><p:cNvPr id="4" name="Nested"/></p:nvPicPr><p:spPr><a:grpFill/></p:spPr></p:pic></p:grpSp></p:spTree></p:cSld></p:sld>"#,
            "ppt/slides/slide1.xml",
            &mut budget,
        )
        .unwrap();
        let data = common_slide_data(
            &root,
            &[],
            "ppt/slides/slide1.xml",
            &mut budget,
            ShapeElements::WithConnectors,
        )
        .unwrap();

        assert_eq!(data.background, None);
        let ShapeNode::Shape(placeholder) = &data.shapes[0] else {
            panic!("expected a shape");
        };
        assert_eq!(placeholder.fill, None);
        let ShapeNode::Group(group) = &data.shapes[1] else {
            panic!("expected a group");
        };
        let ShapeNode::Picture(nested) = &group.children[0] else {
            panic!("expected a picture");
        };
        assert_eq!(nested.fill, None);
    }

    #[test]
    fn parses_text_formatting_and_nested_shape_types() {
        let limits = ParseLimits::default();
        let mut budget = ParseBudget::new(&limits);
        let root = parse_xml(
            br#"<p:sld><p:cSld name="Test"><p:spTree><p:sp><p:nvSpPr><p:cNvPr id="2" name="Title"/><p:nvPr><p:ph type="title"/></p:nvPr></p:nvSpPr><p:spPr><a:xfrm><a:off x="1" y="2"/><a:ext cx="3" cy="4"/></a:xfrm><a:prstGeom prst="roundRect"><a:avLst><a:gd name="adj" fmla="val 20000"/></a:avLst></a:prstGeom><a:solidFill><a:schemeClr val="accent1"/></a:solidFill></p:spPr><p:txBody><a:bodyPr anchor="ctr" compatLnSpc="1"><a:normAutofit fontScale="85000" lnSpcReduction="12000"/></a:bodyPr><a:p><a:pPr algn="ctr"/><a:r><a:rPr sz="2400" b="1"><a:solidFill><a:srgbClr val="FFFFFF"/></a:solidFill><a:latin typeface="Aptos"/></a:rPr><a:t>Hello</a:t></a:r></a:p></p:txBody></p:sp></p:spTree></p:cSld></p:sld>"#,
            "ppt/slides/slide1.xml",
            &mut budget,
        )
        .unwrap();
        let data = common_slide_data(
            &root,
            &[],
            "ppt/slides/slide1.xml",
            &mut budget,
            ShapeElements::WithConnectors,
        )
        .unwrap();
        let ShapeNode::Shape(shape) = &data.shapes[0] else {
            panic!("expected shape");
        };
        assert_eq!(shape.geometry, "roundRect");
        assert_eq!(shape.adjust_values.get("adj"), Some(&0.2));
        assert_eq!(shape.base.transform.width, 3);
        assert_eq!(
            shape.text.as_ref().unwrap().autofit,
            Some(TextAutofit::Normal {
                font_scale: Some(0.85),
                line_space_reduction: Some(0.12),
            })
        );
        assert_eq!(shape.text.as_ref().unwrap().compat_line_spacing, Some(true));
        assert_eq!(
            shape.text.as_ref().unwrap().paragraphs[0].runs[0].text,
            "Hello"
        );
        assert_eq!(
            shape.text.as_ref().unwrap().paragraphs[0].runs[0]
                .properties
                .font_size_pt,
            Some(24.0)
        );
    }

    #[test]
    fn reads_run_spacing_as_points_and_rejects_out_of_range_values() {
        let spacing = |attributes: &str| {
            let limits = ParseLimits::default();
            let mut budget = ParseBudget::new(&limits);
            let xml = format!("<a:rPr {attributes}/>");
            let root = parse_xml(xml.as_bytes(), "ppt/slides/slide1.xml", &mut budget).unwrap();
            parse_run_properties(Some(&root)).spacing_pt
        };

        assert_eq!(spacing(r#"spc="600""#), Some(6.0));
        assert_eq!(spacing(r#"spc="-100""#), Some(-1.0));
        assert_eq!(spacing(r#"spc="0""#), Some(0.0));
        assert_eq!(spacing(r#"spc="400000""#), Some(4000.0));
        assert_eq!(spacing(r#"spc="-400000""#), Some(-4000.0));
        for value in [
            "900000",
            "-2147483648",
            "400001",
            "-400001",
            "NaN",
            "inf",
            "1.5",
        ] {
            assert_eq!(spacing(&format!("spc=\"{value}\"")), None);
        }
        assert_eq!(spacing(r#"sz="1800""#), None);
    }

    #[test]
    fn a_smart_art_frame_finds_the_drawing_beside_its_data_part() {
        let relationship = |id: &str, kind: &str, target: &str| Relationship {
            id: id.to_owned(),
            relationship_type: format!("http://example/{kind}"),
            target: format!("../diagrams/{target}"),
            target_mode: crate::TargetMode::Internal,
            resolved_target: Some(format!("ppt/diagrams/{target}")),
        };
        let relationships = [
            relationship("rId3", "diagramData", "data4.xml"),
            relationship("rId8", "diagramData", "data9.xml"),
            relationship("rId7", "diagramDrawing", "drawing4.xml"),
            relationship("rId9", "diagramDrawing", "drawing9.xml"),
        ];
        let limits = ParseLimits::default();
        let mut budget = ParseBudget::new(&limits);
        let root = parse_xml(
            br#"<p:sld><p:cSld><p:spTree><p:graphicFrame><a:graphic><a:graphicData uri="http://schemas.openxmlformats.org/drawingml/2006/diagram"><dgm:relIds r:dm="rId8" r:lo="rId4" r:qs="rId5" r:cs="rId6"/></a:graphicData></a:graphic></p:graphicFrame></p:spTree></p:cSld></p:sld>"#,
            "ppt/slides/slide1.xml",
            &mut budget,
        )
        .unwrap();
        let data = common_slide_data(
            &root,
            &relationships,
            "ppt/slides/slide1.xml",
            &mut budget,
            ShapeElements::WithConnectors,
        )
        .unwrap();
        let ShapeNode::GraphicFrame(frame) = &data.shapes[0] else {
            panic!("expected a graphic frame");
        };
        let GraphicFrameData::Diagram {
            drawing_part_path, ..
        } = &frame.data
        else {
            panic!("expected a diagram");
        };
        assert_eq!(
            drawing_part_path.as_deref(),
            Some("ppt/diagrams/drawing9.xml")
        );
    }

    #[test]
    fn keeps_blip_colour_effects_in_document_order() {
        let limits = ParseLimits::default();
        let mut budget = ParseBudget::new(&limits);
        let root = parse_xml(
            br#"<p:sld><p:cSld><p:spTree><p:pic><p:nvPicPr><p:cNvPr id="7" name="Logo"/></p:nvPicPr><p:blipFill><a:blip r:embed="rId3"><a:clrChange><a:clrFrom><a:srgbClr val="FFFFFF"/></a:clrFrom><a:clrTo><a:srgbClr val="FFFFFF"><a:alpha val="0"/></a:srgbClr></a:clrTo></a:clrChange><a:duotone><a:schemeClr val="bg2"><a:shade val="45000"/></a:schemeClr><a:prstClr val="white"/></a:duotone><a:biLevel thresh="25000"/><a:alphaModFix amt="20000"/><a:extLst/></a:blip><a:stretch/></p:blipFill><p:spPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="10" cy="10"/></a:xfrm></p:spPr></p:pic></p:spTree></p:cSld></p:sld>"#,
            "ppt/slides/slide1.xml",
            &mut budget,
        )
        .unwrap();
        let data = common_slide_data(
            &root,
            &[],
            "ppt/slides/slide1.xml",
            &mut budget,
            ShapeElements::WithConnectors,
        )
        .unwrap();
        let ShapeNode::Picture(picture) = &data.shapes[0] else {
            panic!("expected picture");
        };

        assert_eq!(
            picture.effects,
            vec![
                BlipEffect::ColorChange {
                    use_alpha: true,
                    from: Some(ColorValue {
                        rgb: Some("FFFFFF".to_owned()),
                        ..ColorValue::default()
                    }),
                    to: Some(ColorValue {
                        rgb: Some("FFFFFF".to_owned()),
                        transforms: vec![ColorTransform::Alpha(0.0)],
                        ..ColorValue::default()
                    }),
                },
                BlipEffect::Duotone {
                    shadow: Some(ColorValue {
                        theme_color: Some("background2".to_owned()),
                        transforms: vec![ColorTransform::Shade(0.45)],
                        ..ColorValue::default()
                    }),
                    highlight: Some(ColorValue {
                        rgb: Some("FFFFFF".to_owned()),
                        ..ColorValue::default()
                    }),
                },
                BlipEffect::BiLevel { threshold: 0.25 },
                BlipEffect::Alpha { amount: 0.2 },
            ]
        );
    }

    #[test]
    fn reads_lum_brightness_and_contrast_as_signed_fractions() {
        let limits = ParseLimits::default();
        let mut budget = ParseBudget::new(&limits);
        let root = parse_xml(
            br#"<p:sld><p:cSld><p:spTree><p:pic><p:nvPicPr><p:cNvPr id="7" name="Washout"/></p:nvPicPr><p:blipFill><a:blip r:embed="rId3"><a:lum bright="70000" contrast="-70000"/></a:blip><a:stretch/></p:blipFill><p:spPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="10" cy="10"/></a:xfrm></p:spPr></p:pic><p:pic><p:nvPicPr><p:cNvPr id="8" name="Bare"/></p:nvPicPr><p:blipFill><a:blip r:embed="rId3"><a:lum/></a:blip><a:stretch/></p:blipFill><p:spPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="10" cy="10"/></a:xfrm></p:spPr></p:pic><p:pic><p:nvPicPr><p:cNvPr id="9" name="Beyond"/></p:nvPicPr><p:blipFill><a:blip r:embed="rId3"><a:lum bright="-400000" contrast="400000"/></a:blip><a:stretch/></p:blipFill><p:spPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="10" cy="10"/></a:xfrm></p:spPr></p:pic></p:spTree></p:cSld></p:sld>"#,
            "ppt/slides/slide1.xml",
            &mut budget,
        )
        .unwrap();
        let data = common_slide_data(
            &root,
            &[],
            "ppt/slides/slide1.xml",
            &mut budget,
            ShapeElements::WithConnectors,
        )
        .unwrap();
        let effects: Vec<_> = data
            .shapes
            .iter()
            .map(|node| match node {
                ShapeNode::Picture(picture) => picture.effects.clone(),
                _ => panic!("expected picture"),
            })
            .collect();

        assert_eq!(
            effects,
            vec![
                vec![BlipEffect::Luminance {
                    brightness: 0.7,
                    contrast: -0.7
                }],
                vec![BlipEffect::Luminance {
                    brightness: 0.0,
                    contrast: 0.0
                }],
                vec![BlipEffect::Luminance {
                    brightness: -1.0,
                    contrast: 1.0
                }],
            ]
        );
    }

    #[test]
    fn reads_a_gradient_fill_on_an_outline() {
        let limits = ParseLimits::default();
        let mut budget = ParseBudget::new(&limits);
        let root = parse_xml(
            br#"<p:sld><p:cSld><p:spTree><p:sp><p:nvSpPr><p:cNvPr id="2" name="Spoke"/></p:nvSpPr><p:spPr><a:prstGeom prst="line"><a:avLst/></a:prstGeom><a:ln w="19050"><a:gradFill><a:gsLst><a:gs pos="0"><a:srgbClr val="C00000"/></a:gs><a:gs pos="100000"><a:srgbClr val="C2C2C2"/></a:gs></a:gsLst><a:lin ang="5400000" scaled="1"/></a:gradFill></a:ln></p:spPr></p:sp></p:spTree></p:cSld></p:sld>"#,
            "ppt/slides/slide1.xml",
            &mut budget,
        )
        .unwrap();
        let data = common_slide_data(
            &root,
            &[],
            "ppt/slides/slide1.xml",
            &mut budget,
            ShapeElements::WithConnectors,
        )
        .unwrap();
        let ShapeNode::Shape(shape) = &data.shapes[0] else {
            panic!("expected shape");
        };
        let outline = shape.outline.as_ref().unwrap();

        assert_eq!(outline.width, Some(19_050.0));
        assert!(outline.color.is_none());
        let gradient = outline.gradient.as_ref().unwrap();
        assert_eq!(gradient.gradient_type, "linear");
        assert_eq!(gradient.angle, Some(90.0));
        assert_eq!(gradient.stops.len(), 2);
        assert_eq!(gradient.stops[0].color.rgb.as_deref(), Some("C00000"));
        assert_eq!(gradient.stops[1].position, 100_000.0);
        assert!(
            shape
                .style
                .as_ref()
                .is_none_or(|style| !style.line_disabled)
        );
    }

    #[test]
    fn reads_line_spacing_as_a_percentage_or_an_exact_height() {
        let spacing = |body: &str| {
            let limits = ParseLimits::default();
            let mut budget = ParseBudget::new(&limits);
            let xml = format!("<a:pPr>{body}</a:pPr>");
            let root = parse_xml(
                xml.as_bytes(),
                "ppt/slideMasters/slideMaster1.xml",
                &mut budget,
            )
            .unwrap();
            parse_paragraph_properties(Some(&root)).line_spacing
        };

        assert_eq!(
            spacing(r#"<a:lnSpc><a:spcPct val="80000"/></a:lnSpc>"#),
            Some(LineSpacing::Percent { value: 0.8 })
        );
        assert_eq!(
            spacing(r#"<a:lnSpc><a:spcPts val="1600"/></a:lnSpc>"#),
            Some(LineSpacing::Points { value: 16.0 })
        );
        assert_eq!(
            spacing(r#"<a:lnSpc><a:spcPct val="150000"/></a:lnSpc>"#),
            Some(LineSpacing::Percent { value: 1.5 })
        );
        for (raw, value) in [("0", 0.0), ("150%", 1.5), ("13200000", 132.0)] {
            assert_eq!(
                spacing(&format!(r#"<a:lnSpc><a:spcPct val="{raw}"/></a:lnSpc>"#)),
                Some(LineSpacing::Percent { value })
            );
        }
        for raw in ["-1", "13200001", "NaN", "inf"] {
            assert_eq!(
                spacing(&format!(r#"<a:lnSpc><a:spcPct val="{raw}"/></a:lnSpc>"#)),
                None
            );
        }
        assert_eq!(
            spacing(r#"<a:lnSpc><a:spcPts val="0"/></a:lnSpc>"#),
            Some(LineSpacing::Points { value: 0.0 })
        );
        assert_eq!(
            spacing(r#"<a:lnSpc><a:spcPts val="158401"/></a:lnSpc>"#),
            None
        );
        assert_eq!(spacing(""), None);
    }

    #[test]
    fn reads_the_space_before_and_after_a_paragraph() {
        let properties = |body: &str| {
            let limits = ParseLimits::default();
            let mut budget = ParseBudget::new(&limits);
            let xml = format!("<a:pPr>{body}</a:pPr>");
            let root = parse_xml(
                xml.as_bytes(),
                "ppt/slideMasters/slideMaster1.xml",
                &mut budget,
            )
            .unwrap();
            parse_paragraph_properties(Some(&root))
        };

        let both = properties(
            r#"<a:spcBef><a:spcPts val="1000"/></a:spcBef><a:spcAft><a:spcPct val="20000"/></a:spcAft>"#,
        );
        assert_eq!(both.space_before, Some(LineSpacing::Points { value: 10.0 }));
        assert_eq!(both.space_after, Some(LineSpacing::Percent { value: 0.2 }));

        let reset = properties(r#"<a:spcBef><a:spcPct val="0"/></a:spcBef>"#);
        assert_eq!(
            reset.space_before,
            Some(LineSpacing::Percent { value: 0.0 })
        );
        assert_eq!(reset.space_after, None);

        let contradictory =
            properties(r#"<a:spcBef><a:spcPct val="50000"/><a:spcPts val="1200"/></a:spcBef>"#);
        assert_eq!(
            contradictory.space_before,
            Some(LineSpacing::Percent { value: 0.5 })
        );

        assert_eq!(
            properties(r#"<a:spcAft><a:spcPts val="158401"/></a:spcAft>"#).space_after,
            None
        );
        assert_eq!(properties("").space_before, None);

        let json = serde_json::to_value(&both).unwrap();
        assert_eq!(json["spaceBefore"]["type"], "points");
        assert_eq!(json["spaceAfter"]["value"], 0.2);
        assert!(
            serde_json::to_value(properties(""))
                .unwrap()
                .get("spaceBefore")
                .is_none()
        );
    }

    #[test]
    fn a_run_baseline_reads_as_a_signed_percentage() {
        for (value, expected) in [
            ("150000", Some(150.0)),
            ("-150000", Some(-150.0)),
            ("2147483647", Some(2147483.647)),
            ("-2147483648", Some(-2147483.648)),
            ("2147483648", None),
            ("-2147483649", None),
            ("NaN", None),
            ("inf", None),
            ("1.5", None),
        ] {
            let element = XmlElement::new("a:rPr").with_attribute("baseline", value);
            assert_eq!(
                parse_run_properties(Some(&element)).baseline_pct,
                expected,
                "{value}"
            );
        }
        let limits = ParseLimits::default();
        let mut budget = ParseBudget::new(&limits);
        let root = parse_xml(
            br#"<p:sld><p:cSld><p:spTree><p:sp><p:nvSpPr><p:cNvPr id="2" name="Body"/><p:nvPr/></p:nvSpPr><p:spPr/><p:txBody><a:bodyPr/><a:lstStyle/><a:p><a:pPr><a:defRPr baseline="0"/></a:pPr><a:r><a:rPr sz="1200"/><a:t>base</a:t></a:r><a:r><a:rPr sz="1200" baseline="30000"/><a:t>up</a:t></a:r><a:r><a:rPr sz="1200" baseline="-25000"/><a:t>down</a:t></a:r><a:r><a:rPr sz="1200" baseline="nonsense"/><a:t>junk</a:t></a:r></a:p></p:txBody></p:sp></p:spTree></p:cSld></p:sld>"#,
            "ppt/slides/slide1.xml",
            &mut budget,
        )
        .unwrap();
        let data = common_slide_data(
            &root,
            &[],
            "ppt/slides/slide1.xml",
            &mut budget,
            ShapeElements::WithConnectors,
        )
        .unwrap();
        let ShapeNode::Shape(shape) = &data.shapes[0] else {
            panic!("expected shape");
        };
        let text = shape.text.as_ref().unwrap();
        let baselines: Vec<Option<f64>> = text.paragraphs[0]
            .runs
            .iter()
            .map(|run| run.properties.baseline_pct)
            .collect();
        assert_eq!(baselines, [None, Some(30.0), Some(-25.0), None]);
        assert_eq!(
            text.paragraphs[0]
                .properties
                .default_run
                .as_ref()
                .unwrap()
                .baseline_pct,
            Some(0.0)
        );
    }

    #[test]
    fn a_run_reads_its_caps_token_and_refuses_junk() {
        let limits = ParseLimits::default();
        let mut budget = ParseBudget::new(&limits);
        let mut caps = Vec::new();
        for token in ["all", "small", "none", "ALL", "bogus"] {
            let element = parse_xml(
                format!(r#"<a:rPr cap="{token}"/>"#).as_bytes(),
                "ppt/slides/slide1.xml",
                &mut budget,
            )
            .unwrap();
            caps.push(parse_run_properties(Some(&element)).caps);
        }
        assert_eq!(
            caps,
            [
                Some(TextCaps::All),
                Some(TextCaps::Small),
                Some(TextCaps::None),
                None,
                None
            ]
        );
        let element = parse_xml(br#"<a:rPr/>"#, "ppt/slides/slide1.xml", &mut budget).unwrap();
        assert_eq!(parse_run_properties(Some(&element)).caps, None);
    }

    #[test]
    fn reads_a_shape_list_style_into_its_text_body() {
        let limits = ParseLimits::default();
        let mut budget = ParseBudget::new(&limits);
        let root = parse_xml(
            br#"<p:sld><p:cSld><p:spTree><p:sp><p:nvSpPr><p:cNvPr id="2" name="Body"/><p:nvPr/></p:nvSpPr><p:spPr/><p:txBody><a:bodyPr/><a:lstStyle><a:lvl1pPr marL="342900" indent="-342900"><a:buChar char="&#8226;"/><a:defRPr sz="6600" b="1"/></a:lvl1pPr><a:lvl3pPr><a:buChar char="&#8211;"/></a:lvl3pPr></a:lstStyle><a:p><a:r><a:rPr lang="en"/><a:t>Item</a:t></a:r></a:p></p:txBody></p:sp></p:spTree></p:cSld></p:sld>"#,
            "ppt/slides/slide1.xml",
            &mut budget,
        )
        .unwrap();
        let data = common_slide_data(
            &root,
            &[],
            "ppt/slides/slide1.xml",
            &mut budget,
            ShapeElements::WithConnectors,
        )
        .unwrap();
        let ShapeNode::Shape(shape) = &data.shapes[0] else {
            panic!("expected shape");
        };
        let body = shape.text.as_ref().expect("text body");
        assert_eq!(body.list_style.len(), 9);
        let level1 = &body.list_style[0];
        assert_eq!(level1.margin_left, Some(342_900));
        assert_eq!(level1.indent, Some(-342_900));
        assert_eq!(
            level1.bullet,
            Some(Bullet::Character {
                value: "\u{2022}".to_owned()
            })
        );
        assert_eq!(
            level1.default_run.as_ref().and_then(|run| run.font_size_pt),
            Some(66.0)
        );
        assert_eq!(body.list_style[1].bullet, None);
        assert_eq!(
            body.list_style[2].bullet,
            Some(Bullet::Character {
                value: "\u{2013}".to_owned()
            })
        );
    }

    #[test]
    fn a_body_without_a_list_style_carries_none() {
        let limits = ParseLimits::default();
        let mut budget = ParseBudget::new(&limits);
        let root = parse_xml(
            br#"<p:sld><p:cSld><p:spTree><p:sp><p:nvSpPr><p:cNvPr id="3" name="Plain"/><p:nvPr/></p:nvSpPr><p:spPr/><p:txBody><a:bodyPr/><a:lstStyle/><a:p><a:r><a:rPr lang="en"/><a:t>Hi</a:t></a:r></a:p></p:txBody></p:sp></p:spTree></p:cSld></p:sld>"#,
            "ppt/slides/slide1.xml",
            &mut budget,
        )
        .unwrap();
        let data = common_slide_data(
            &root,
            &[],
            "ppt/slides/slide1.xml",
            &mut budget,
            ShapeElements::WithConnectors,
        )
        .unwrap();
        let ShapeNode::Shape(shape) = &data.shapes[0] else {
            panic!("expected shape");
        };
        let body = shape.text.as_ref().unwrap();
        assert!(body.list_style.is_empty());
        let json = serde_json::to_value(body).unwrap();
        assert!(json.get("listStyle").is_none());
        assert!(json.get("defaultListStyle").is_none());
        assert!(json.get("verticalOverflow").is_none());
        assert!(json.get("horizontalOverflow").is_none());
        assert_eq!(serde_json::from_value::<TextBody>(json).unwrap(), *body);
    }

    #[test]
    fn text_columns_parse_count_spacing_and_direction() {
        let limits = ParseLimits::default();
        let mut budget = ParseBudget::new(&limits);
        let root = parse_xml(
            br#"<p:txBody><a:bodyPr numCol="2" spcCol="457200" rtlCol="1"/><a:p/></p:txBody>"#,
            "text.xml",
            &mut budget,
        )
        .unwrap();
        let body = parse_text_body(&root, "text.xml", &mut budget).unwrap();
        let json = serde_json::to_value(&body).unwrap();
        assert_eq!(json["numCol"], 2);
        assert_eq!(json["spcCol"], 457_200);
        assert_eq!(json["rtlCol"], true);
        assert_eq!(serde_json::from_value::<TextBody>(json).unwrap(), body);
    }

    #[test]
    fn text_columns_default_and_invalid_attributes_keep_the_legacy_json() {
        for count in ["", "0", "17", "-1", "two"] {
            let limits = ParseLimits::default();
            let mut budget = ParseBudget::new(&limits);
            let xml = format!(r#"<p:txBody><a:bodyPr numCol="{count}"/><a:p/></p:txBody>"#);
            let root = parse_xml(xml.as_bytes(), "text.xml", &mut budget).unwrap();
            let body = parse_text_body(&root, "text.xml", &mut budget).unwrap();
            let json = serde_json::to_value(body).unwrap();
            assert!(json.get("numCol").is_none(), "{count}");
            assert!(json.get("spcCol").is_none());
            assert!(json.get("rtlCol").is_none());
        }
    }

    #[test]
    fn text_columns_default_attributes_serialize_identically_to_absent_attributes() {
        let parse = |attributes: &str| {
            let limits = ParseLimits::default();
            let mut budget = ParseBudget::new(&limits);
            let xml = format!(r#"<p:txBody><a:bodyPr {attributes}/><a:p/></p:txBody>"#);
            let root = parse_xml(xml.as_bytes(), "text.xml", &mut budget).unwrap();
            serde_json::to_vec(&parse_text_body(&root, "text.xml", &mut budget).unwrap()).unwrap()
        };
        let absent = parse("");
        for attributes in [
            r#"rtlCol="0""#,
            r#"spcCol="0""#,
            r#"numCol="1""#,
            r#"numCol="1" rtlCol="0" spcCol="0""#,
        ] {
            assert_eq!(parse(attributes), absent, "{attributes}");
        }
    }

    #[test]
    fn text_columns_preserve_the_maximum_column_count() {
        let limits = ParseLimits::default();
        let mut budget = ParseBudget::new(&limits);
        let root = parse_xml(
            br#"<p:txBody><a:bodyPr numCol="16" spcCol="0" rtlCol="0"/><a:p/></p:txBody>"#,
            "text.xml",
            &mut budget,
        )
        .unwrap();
        let body = parse_text_body(&root, "text.xml", &mut budget).unwrap();
        let json = serde_json::to_value(&body).unwrap();
        assert_eq!(json["numCol"], 16);
        assert_eq!(json["spcCol"], 0);
        assert_eq!(json["rtlCol"], false);
        assert_eq!(serde_json::from_value::<TextBody>(json).unwrap(), body);
    }

    #[test]
    fn reads_default_list_properties_and_bullet_overrides() {
        let limits = ParseLimits::default();
        let mut budget = ParseBudget::new(&limits);
        let root = parse_xml(
            br#"<p:txBody><a:lstStyle><a:defPPr><a:buFont typeface="Arial"/><a:buClr><a:srgbClr val="D02020"/></a:buClr><a:buSzPct val="50000"/><a:defRPr sz="2400"/></a:defPPr><a:lvl1pPr><a:buSzPts val="1200"/></a:lvl1pPr><a:lvl2pPr><a:buFontTx/><a:buClrTx/><a:buSzTx/></a:lvl2pPr></a:lstStyle><a:p/></p:txBody>"#,
            "text.xml",
            &mut budget,
        ).unwrap();
        let body = parse_text_body(&root, "text.xml", &mut budget).unwrap();
        let defaults = body.default_list_style.as_ref().unwrap();
        assert_eq!(
            defaults.default_run.as_ref().unwrap().font_size_pt,
            Some(24.0)
        );
        assert_eq!(
            defaults.bullet_font,
            Some(BulletFont::Typeface("Arial".to_owned()))
        );
        let Some(BulletColor::Color(color)) = &defaults.bullet_color else {
            panic!("bullet color")
        };
        assert_eq!(color.rgb.as_deref(), Some("D02020"));
        assert_eq!(defaults.bullet_size, Some(BulletSize::Percent(0.5)));
        assert_eq!(
            body.list_style[0].bullet_size,
            Some(BulletSize::Points(12.0))
        );
        assert_eq!(body.list_style[1].bullet_size, Some(BulletSize::FollowText));
        assert_eq!(body.list_style[1].bullet_font, Some(BulletFont::FollowText));
        assert_eq!(
            body.list_style[1].bullet_color,
            Some(BulletColor::FollowText)
        );
        let json = serde_json::to_string(&body).unwrap();
        assert_eq!(serde_json::from_str::<TextBody>(&json).unwrap(), body);
    }

    #[test]
    fn reads_a_right_margin_from_a_list_style_and_a_paragraph() {
        let limits = ParseLimits::default();
        let mut budget = ParseBudget::new(&limits);
        let root = parse_xml(
            br#"<p:txBody><a:lstStyle><a:defPPr marR="228600"/><a:lvl1pPr marL="342900" marR="914400"/><a:lvl2pPr marR="0"/></a:lstStyle><a:p><a:pPr marR="457200"/><a:r><a:t>Item</a:t></a:r></a:p><a:p/></p:txBody>"#,
            "text.xml",
            &mut budget,
        )
        .unwrap();
        let body = parse_text_body(&root, "text.xml", &mut budget).unwrap();
        assert_eq!(
            body.default_list_style.as_ref().unwrap().margin_right,
            Some(228_600)
        );
        assert_eq!(body.list_style[0].margin_right, Some(914_400));
        assert_eq!(body.list_style[1].margin_right, Some(0));
        assert_eq!(body.list_style[2].margin_right, None);
        assert_eq!(body.paragraphs[0].properties.margin_right, Some(457_200));
        assert_eq!(body.paragraphs[1].properties.margin_right, None);
        let json = serde_json::to_value(&body).unwrap();
        assert!(
            json["paragraphs"][1]["properties"]
                .get("marginRight")
                .is_none()
        );
        assert_eq!(serde_json::from_value::<TextBody>(json).unwrap(), body);
    }

    #[test]
    fn a_run_gradient_fill_resolves_to_a_colour() {
        for (fill, expected) in [
            (
                r#"<a:gradFill><a:gsLst><a:gs pos="100000"><a:srgbClr val="FF0000"/></a:gs><a:gs pos="0"><a:srgbClr val="FFFFFF"/></a:gs></a:gsLst></a:gradFill>"#,
                Some("FFFFFF"),
            ),
            (
                r#"<a:solidFill><a:srgbClr val="112233"/></a:solidFill><a:gradFill><a:gsLst><a:gs pos="0"><a:srgbClr val="FFFFFF"/></a:gs></a:gsLst></a:gradFill>"#,
                Some("112233"),
            ),
            (
                r#"<a:gradFill><a:gsLst><a:gs pos="-1"><a:srgbClr val="FF0000"/></a:gs><a:gs pos="NaN"><a:srgbClr val="FF0000"/></a:gs><a:gs pos="100001"><a:srgbClr val="FF0000"/></a:gs><a:gs pos="50000"><a:srgbClr val="ABCDEF"/></a:gs></a:gsLst></a:gradFill>"#,
                Some("ABCDEF"),
            ),
            ("<a:gradFill><a:gsLst/></a:gradFill>", None),
            ("", None),
        ] {
            let limits = ParseLimits::default();
            let mut budget = ParseBudget::new(&limits);
            let xml = format!("<a:rPr>{fill}</a:rPr>");
            let root = parse_xml(xml.as_bytes(), "ppt/slides/slide1.xml", &mut budget).unwrap();
            assert_eq!(
                parse_run_properties(Some(&root)).color,
                expected.map(|rgb| ColorValue {
                    rgb: Some(rgb.to_owned()),
                    ..ColorValue::default()
                }),
                "{fill}",
            );
        }
    }

    #[test]
    fn reads_a_picture_source_crop_and_its_own_geometry() {
        let limits = ParseLimits::default();
        let mut budget = ParseBudget::new(&limits);
        let root = parse_xml(
            br#"<p:sld><p:cSld><p:spTree><p:pic><p:nvPicPr><p:cNvPr id="7" name="Screenshot"/><p:nvPr/></p:nvPicPr><p:blipFill><a:blip r:embed="rId2"/><a:srcRect t="251" b="16720"/></p:blipFill><p:spPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="400" cy="200"/></a:xfrm><a:prstGeom prst="ellipse"><a:avLst/></a:prstGeom></p:spPr></p:pic></p:spTree></p:cSld></p:sld>"#,
            "ppt/slides/slide1.xml",
            &mut budget,
        )
        .unwrap();
        let data = common_slide_data(
            &root,
            &[],
            "ppt/slides/slide1.xml",
            &mut budget,
            ShapeElements::WithConnectors,
        )
        .unwrap();
        let ShapeNode::Picture(picture) = &data.shapes[0] else {
            panic!("expected picture");
        };
        assert_eq!(picture.crop.top, 251);
        assert_eq!(picture.crop.bottom, 16_720);
        assert_eq!(picture.crop.left, 0);
        assert_eq!(picture.geometry, "ellipse");
        let json = serde_json::to_value(picture).unwrap();
        assert!(json.get("paths").is_none());
        assert_eq!(serde_json::from_value::<Picture>(json).unwrap(), *picture);
    }

    #[test]
    fn custom_geometry_picture_paths_are_normalized() {
        for dimensions in [r#"w="100" h="100""#, ""] {
            let limits = ParseLimits::default();
            let mut budget = ParseBudget::new(&limits);
            let xml = format!(
                r#"<p:sld><p:cSld><p:spTree><p:pic><p:nvPicPr><p:cNvPr id="7" name="Triangle"/></p:nvPicPr><p:spPr><a:xfrm><a:ext cx="100" cy="100"/></a:xfrm><a:custGeom><a:pathLst><a:path {dimensions}><a:moveTo><a:pt x="50" y="0"/></a:moveTo><a:lnTo><a:pt x="100" y="100"/></a:lnTo><a:lnTo><a:pt x="0" y="100"/></a:lnTo><a:close/></a:path></a:pathLst></a:custGeom></p:spPr></p:pic></p:spTree></p:cSld></p:sld>"#
            );
            let root = parse_xml(xml.as_bytes(), "slide.xml", &mut budget).unwrap();
            let data = common_slide_data(
                &root,
                &[],
                "slide.xml",
                &mut budget,
                ShapeElements::WithConnectors,
            )
            .unwrap();
            let ShapeNode::Picture(picture) = &data.shapes[0] else {
                panic!("expected picture");
            };
            assert_eq!(picture.geometry, "custom");
            let json = serde_json::to_value(picture).unwrap();
            let paths: Vec<CustomGeometryPath> =
                serde_json::from_value(json.get("paths").cloned().expect("custom picture paths"))
                    .unwrap();
            assert_eq!(paths.len(), 1);
            assert_eq!(
                paths[0].commands,
                vec![
                    GeometryPathCommand::Move { x: 0.5, y: 0.0 },
                    GeometryPathCommand::Line { x: 1.0, y: 1.0 },
                    GeometryPathCommand::Line { x: 0.0, y: 1.0 },
                    GeometryPathCommand::Close,
                ]
            );
        }
    }

    #[test]
    fn a_picture_preset_takes_precedence_over_custom_geometry() {
        let limits = ParseLimits::default();
        let mut budget = ParseBudget::new(&limits);
        let element = parse_xml(
            br#"<p:pic><p:spPr><a:custGeom><a:pathLst><a:path w="100" h="100"><a:moveTo><a:pt x="50" y="0"/></a:moveTo><a:lnTo><a:pt x="100" y="100"/></a:lnTo><a:close/></a:path></a:pathLst></a:custGeom><a:prstGeom prst="ellipse"/></p:spPr></p:pic>"#,
            "slide.xml",
            &mut budget,
        )
        .unwrap();
        let picture = parse_picture(&element, &[], "slide.xml", &mut budget).unwrap();
        assert_eq!(picture.geometry, "ellipse");
        assert!(
            serde_json::to_value(picture)
                .unwrap()
                .get("paths")
                .is_none()
        );
    }

    #[test]
    fn a_picture_embedded_through_the_svg_extension_resolves_its_media_part() {
        let picture = svg_extension_picture(
            br#"<a:blip><a:extLst><a:ext uri="{96DAC541-7B7A-43D3-8B79-37D633B846F1}"><asvg:svgBlip xmlns:asvg="http://schemas.microsoft.com/office/drawing/2016/SVG/main" r:embed="rId4"/></a:ext></a:extLst></a:blip>"#,
        );
        assert_eq!(picture.relationship_id.as_deref(), Some("rId4"));
        assert_eq!(
            picture.media_part_path.as_deref(),
            Some("ppt/media/vector.svg")
        );
    }

    #[test]
    fn an_unusable_blip_relationship_resolves_through_the_svg_extension() {
        for blip in [
            br#"<a:blip r:embed=""><a:extLst><a:ext uri="{96DAC541-7B7A-43D3-8B79-37D633B846F1}"><asvg:svgBlip xmlns:asvg="http://schemas.microsoft.com/office/drawing/2016/SVG/main" r:embed="rId4"/></a:ext></a:extLst></a:blip>"#.as_slice(),
            br#"<a:blip r:embed="rId99"><a:extLst><a:ext uri="{96DAC541-7B7A-43D3-8B79-37D633B846F1}"><asvg:svgBlip xmlns:asvg="http://schemas.microsoft.com/office/drawing/2016/SVG/main" r:embed="rId4"/></a:ext></a:extLst></a:blip>"#,
        ] {
            let picture = svg_extension_picture(blip);
            assert_eq!(picture.relationship_id.as_deref(), Some("rId4"));
            assert_eq!(
                picture.media_part_path.as_deref(),
                Some("ppt/media/vector.svg")
            );
        }
    }

    #[test]
    fn a_blip_with_both_relationships_keeps_the_raster_one() {
        let picture = svg_extension_picture(
            br#"<a:blip r:embed="rId2"><a:extLst><a:ext uri="{96DAC541-7B7A-43D3-8B79-37D633B846F1}"><asvg:svgBlip xmlns:asvg="http://schemas.microsoft.com/office/drawing/2016/SVG/main" r:embed="rId4"/></a:ext></a:extLst></a:blip>"#,
        );
        assert_eq!(picture.relationship_id.as_deref(), Some("rId2"));
        assert_eq!(
            picture.media_part_path.as_deref(),
            Some("ppt/media/image1.png")
        );
    }

    #[test]
    fn a_blip_extension_this_parser_does_not_know_leaves_the_picture_unembedded() {
        for blip in [
            br#"<a:blip><a:extLst><a:ext uri="{28A0092B-C50C-407E-A947-70E740481C1C}"><a14:useLocalDpi xmlns:a14="http://schemas.microsoft.com/office/drawing/2010/main" val="0"/></a:ext></a:extLst></a:blip>"#.as_slice(),
            br#"<a:blip><a:extLst><a:ext uri="{28A0092B-C50C-407E-A947-70E740481C1C}"><asvg:svgBlip xmlns:asvg="http://schemas.microsoft.com/office/drawing/2016/SVG/main" r:embed="rId4"/></a:ext></a:extLst></a:blip>"#,
            br#"<a:blip><a:extLst><a:ext uri="{96DAC541-7B7A-43D3-8B79-37D633B846F1}"><asvg:svgBlip xmlns:asvg="http://schemas.microsoft.com/office/drawing/2016/SVG/main"/></a:ext></a:extLst></a:blip>"#,
            br#"<a:blip><a:extLst><a:ext/></a:extLst></a:blip>"#,
            br#"<a:blip><asvg:svgBlip xmlns:asvg="http://schemas.microsoft.com/office/drawing/2016/SVG/main" r:embed="rId4"/></a:blip>"#,
        ] {
            let picture = svg_extension_picture(blip);
            assert_eq!(picture.relationship_id, None);
            assert_eq!(picture.media_part_path, None);
        }
    }

    fn svg_extension_picture(blip: &[u8]) -> Picture {
        let limits = ParseLimits::default();
        let mut budget = ParseBudget::new(&limits);
        let mut slide = br#"<p:sld><p:cSld><p:spTree><p:pic><p:nvPicPr><p:cNvPr id="7" name="Vector"/><p:nvPr/></p:nvPicPr><p:blipFill>"#.to_vec();
        slide.extend_from_slice(blip);
        slide.extend_from_slice(
            br#"<a:stretch><a:fillRect/></a:stretch></p:blipFill><p:spPr/></p:pic></p:spTree></p:cSld></p:sld>"#,
        );
        let root = parse_xml(&slide, "ppt/slides/slide1.xml", &mut budget).unwrap();
        let data = common_slide_data(
            &root,
            &[
                image_relationship("rId2", "image1.png"),
                image_relationship("rId4", "vector.svg"),
            ],
            "ppt/slides/slide1.xml",
            &mut budget,
            ShapeElements::WithConnectors,
        )
        .unwrap();
        let ShapeNode::Picture(picture) = &data.shapes[0] else {
            panic!("expected picture");
        };
        picture.clone()
    }

    #[test]
    fn a_picture_without_a_preset_geometry_reads_as_a_rectangle() {
        let limits = ParseLimits::default();
        let mut budget = ParseBudget::new(&limits);
        let root = parse_xml(
            br#"<p:sld><p:cSld><p:spTree><p:pic><p:nvPicPr><p:cNvPr id="8" name="Photo"/><p:nvPr/></p:nvPicPr><p:blipFill><a:blip r:embed="rId3"/></p:blipFill><p:spPr/></p:pic></p:spTree></p:cSld></p:sld>"#,
            "ppt/slides/slide1.xml",
            &mut budget,
        )
        .unwrap();
        let data = common_slide_data(
            &root,
            &[],
            "ppt/slides/slide1.xml",
            &mut budget,
            ShapeElements::WithConnectors,
        )
        .unwrap();
        let ShapeNode::Picture(picture) = &data.shapes[0] else {
            panic!("expected picture");
        };
        assert_eq!(picture.crop, PictureCrop::default());
        assert_eq!(picture.geometry, "rect");
    }

    #[test]
    fn a_rectangular_picture_serializes_as_it_did_before_pictures_had_a_geometry() {
        let limits = ParseLimits::default();
        let mut budget = ParseBudget::new(&limits);
        let root = parse_xml(
            br#"<p:sld><p:cSld><p:spTree><p:pic><p:nvPicPr><p:cNvPr id="8" name="Photo"/><p:nvPr/></p:nvPicPr><p:blipFill><a:blip r:embed="rId3"/></p:blipFill><p:spPr><a:prstGeom prst="rect"><a:avLst/></a:prstGeom></p:spPr></p:pic><p:pic><p:nvPicPr><p:cNvPr id="9" name="Portrait"/><p:nvPr/></p:nvPicPr><p:blipFill><a:blip r:embed="rId3"/></p:blipFill><p:spPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="400" cy="200"/></a:xfrm><a:prstGeom prst="roundRect"><a:avLst><a:gd name="adj" fmla="val 25000"/></a:avLst></a:prstGeom></p:spPr></p:pic></p:spTree></p:cSld></p:sld>"#,
            "ppt/slides/slide1.xml",
            &mut budget,
        )
        .unwrap();
        let data = common_slide_data(
            &root,
            &[],
            "ppt/slides/slide1.xml",
            &mut budget,
            ShapeElements::WithConnectors,
        )
        .unwrap();
        let (ShapeNode::Picture(rectangle), ShapeNode::Picture(rounded)) =
            (&data.shapes[0], &data.shapes[1])
        else {
            panic!("expected two pictures");
        };
        let json = serde_json::to_value(rectangle).unwrap();
        assert!(json.get("geometry").is_none());
        assert!(json.get("adjustValues").is_none());
        assert_eq!(serde_json::from_value::<Picture>(json).unwrap(), *rectangle);
        let json = serde_json::to_value(rounded).unwrap();
        assert_eq!(json["geometry"], "roundRect");
        assert_eq!(json["adjustValues"]["adj"], 0.25);
    }

    #[test]
    fn unrelated_graphics_keep_their_original_json_without_an_ole_picture() {
        let limits = ParseLimits::default();
        let mut budget = ParseBudget::new(&limits);
        let root = parse_xml(br#"<p:graphicFrame><a:graphic><a:graphicData uri="custom:graphic"><p:oleObj><p:pic><p:blipFill><a:blip r:embed="rId1"/></p:blipFill></p:pic></p:oleObj></a:graphicData></a:graphic></p:graphicFrame>"#, "ppt/slides/slide1.xml", &mut budget).unwrap();
        let frame = parse_graphic_frame(
            &root,
            &[],
            "ppt/slides/slide1.xml",
            &mut budget,
            &BTreeMap::new(),
        )
        .unwrap();
        let json = serde_json::to_string(&frame.data).unwrap();
        assert_eq!(json, r#"{"type":"unknown","uri":"custom:graphic"}"#);
        assert_eq!(
            serde_json::from_str::<GraphicFrameData>(&json).unwrap(),
            frame.data
        );
    }

    #[test]
    fn an_ole_graphic_frame_keeps_its_fallback_picture() {
        let limits = ParseLimits::default();
        let mut budget = ParseBudget::new(&limits);
        let root = parse_xml(
            br#"<p:sld><p:cSld><p:spTree><p:graphicFrame><p:nvGraphicFramePr><p:cNvPr id="9" name="Object 8"/></p:nvGraphicFramePr><p:xfrm><a:off x="10" y="20"/><a:ext cx="30" cy="40"/></p:xfrm><a:graphic><a:graphicData uri="http://schemas.openxmlformats.org/presentationml/2006/ole"><mc:AlternateContent xmlns:mc="http://schemas.openxmlformats.org/markup-compatibility/2006"><mc:Choice Requires="v"><p:oleObj r:id="rId9" progId="MSGraph.Chart.8"><p:embed/><p:pic><p:blipFill><a:blip r:embed="unsupportedChoice"/></p:blipFill></p:pic></p:oleObj></mc:Choice><mc:Fallback><p:oleObj r:id="rId9" progId="MSGraph.Chart.8"><p:embed/><p:pic><p:nvPicPr><p:cNvPr id="9" name="Object 8"/><p:cNvPicPr/><p:nvPr/></p:nvPicPr><p:blipFill><a:blip r:embed="rId10"/></p:blipFill><p:spPr><a:xfrm><a:off x="10" y="20"/><a:ext cx="30" cy="40"/></a:xfrm></p:spPr></p:pic></p:oleObj></mc:Fallback></mc:AlternateContent></a:graphicData></a:graphic></p:graphicFrame></p:spTree></p:cSld></p:sld>"#,
            "ppt/slides/slide1.xml",
            &mut budget,
        )
        .unwrap();
        let relationships = [Relationship {
            id: "rId10".to_owned(),
            relationship_type: String::new(),
            target: "../media/image1.emf".to_owned(),
            target_mode: crate::TargetMode::Internal,
            resolved_target: Some("ppt/media/image1.emf".to_owned()),
        }];

        let data = common_slide_data(
            &root,
            &relationships,
            "ppt/slides/slide1.xml",
            &mut budget,
            ShapeElements::WithConnectors,
        )
        .unwrap();

        let ShapeNode::GraphicFrame(frame) = &data.shapes[0] else {
            panic!("expected a graphic frame");
        };
        let GraphicFrameData::Unknown {
            picture: Some(picture),
            ..
        } = &frame.data
        else {
            panic!("expected the OLE fallback picture, got {:?}", frame.data);
        };
        assert_eq!(
            picture.media_part_path.as_deref(),
            Some("ppt/media/image1.emf")
        );
    }

    #[test]
    fn evaluates_literal_arithmetic_and_reference_adjustment_formulas() {
        let properties = adjustment_properties(
            r#"<a:gd name="adj" fmla="val 20000"/>
               <a:gd name="adj1" fmla="*/ 30000 2 3"/>
               <a:gd name="adj2" fmla="+- adj1 15000 5000"/>
               <a:gd name="adj3" fmla="+/ adj2 10000 2"/>"#,
        );
        let adjustments = parse_adjust_values(Some(&properties), None);

        assert_eq!(adjustments.get("adj"), Some(&0.2));
        assert_eq!(adjustments.get("adj1"), Some(&0.2));
        assert_eq!(adjustments.get("adj2"), Some(&0.3));
        assert_eq!(adjustments.get("adj3"), Some(&0.2));
    }

    #[test]
    fn seeds_standard_geometry_guides_from_extent() {
        let values = standard_guide_values((4_000_000.0, 1_000_000.0));

        for (name, expected) in [
            ("w", 4_000_000.0),
            ("h", 1_000_000.0),
            ("ss", 1_000_000.0),
            ("ls", 4_000_000.0),
            ("hc", 2_000_000.0),
            ("vc", 500_000.0),
            ("l", 0.0),
            ("t", 0.0),
            ("r", 4_000_000.0),
            ("b", 1_000_000.0),
        ] {
            assert_guide_value(&values, name, expected, 1.0);
        }
        for divisor in [2, 3, 4, 5, 6, 8, 10, 12, 32] {
            assert_guide_value(
                &values,
                &format!("wd{divisor}"),
                4_000_000.0 / divisor as f64,
                1.0,
            );
        }
        for divisor in [2, 3, 4, 5, 6, 8] {
            assert_guide_value(
                &values,
                &format!("hd{divisor}"),
                1_000_000.0 / divisor as f64,
                1.0,
            );
        }
        for divisor in [2, 4, 6, 8, 16, 32] {
            assert_guide_value(
                &values,
                &format!("ssd{divisor}"),
                1_000_000.0 / divisor as f64,
                1.0,
            );
        }
        for (name, expected) in [
            ("cd2", 10_800_000.0),
            ("cd4", 5_400_000.0),
            ("cd8", 2_700_000.0),
            ("3cd4", 16_200_000.0),
            ("3cd8", 8_100_000.0),
            ("5cd8", 13_500_000.0),
            ("7cd8", 18_900_000.0),
        ] {
            assert_guide_value(&values, name, expected, 0.0);
        }
    }

    #[test]
    fn evaluates_standard_and_mixed_guide_formulas() {
        let properties = adjustment_properties(
            r#"<a:gd name="fromW" fmla="*/ w 1 16"/>
               <a:gd name="fromH" fmla="*/ h 1 4"/>
               <a:gd name="fromSs" fmla="*/ ss 1 4"/>
               <a:gd name="fromLs" fmla="*/ ls 1 16"/>
               <a:gd name="fromHc" fmla="*/ hc 1 8"/>
               <a:gd name="fromVc" fmla="*/ vc 1 2"/>
               <a:gd name="fromL" fmla="+- l 250000 0"/>
               <a:gd name="fromT" fmla="+- t 250000 0"/>
               <a:gd name="fromR" fmla="*/ r 1 16"/>
               <a:gd name="fromB" fmla="*/ b 1 4"/>
               <a:gd name="fromWd2" fmla="*/ wd2 1 8"/>
               <a:gd name="fromHd2" fmla="*/ hd2 1 2"/>
               <a:gd name="fromSsd4" fmla="val ssd4"/>
               <a:gd name="fromAngle" fmla="*/ cd4 1 54"/>
               <a:gd name="mixed" fmla="+- w 10000 h"/>
               <a:gd name="cancelled" fmla="*/ w 10000 w"/>"#,
        );
        let adjustments = parse_adjust_values(Some(&properties), Some((4_000_000.0, 1_000_000.0)));

        for name in [
            "fromW", "fromH", "fromSs", "fromLs", "fromHc", "fromVc", "fromL", "fromT", "fromR",
            "fromB", "fromWd2", "fromHd2", "fromSsd4",
        ] {
            assert_eq!(adjustments.get(name), Some(&0.25));
        }
        assert_eq!(adjustments.get("fromAngle"), Some(&1.0));
        assert_eq!(adjustments.get("mixed"), Some(&3.01));
        assert_eq!(adjustments.get("cancelled"), Some(&0.1));
    }

    #[test]
    fn extent_relative_adjustment_matches_equivalent_literal() {
        let extent = Some((4_000_000.0, 1_000_000.0));
        let relative = adjustment_properties(r#"<a:gd name="adj" fmla="*/ ss 25000 100000"/>"#);
        let literal = adjustment_properties(r#"<a:gd name="adj" fmla="val 25000"/>"#);

        assert_eq!(
            parse_adjust_values(Some(&relative), extent),
            parse_adjust_values(Some(&literal), extent)
        );
        assert_eq!(
            parse_adjust_values(Some(&relative), extent).get("adj"),
            Some(&0.25)
        );
    }

    #[test]
    fn leaves_extent_guides_absent_without_an_extent() {
        let properties = adjustment_properties(
            r#"<a:gd name="adj" fmla="*/ ss 25000 100000"/>
               <a:gd name="adj1" fmla="val 20000"/>"#,
        );
        let adjustments = parse_adjust_values(Some(&properties), None);

        assert!(!adjustments.contains_key("adj"));
        assert_eq!(adjustments.get("adj1"), Some(&0.2));
    }

    #[test]
    fn selection_operators_keep_the_chosen_operand_units() {
        let extent = Some((4_000_000.0, 1_000_000.0));
        let properties = adjustment_properties(
            r#"<a:gd name="adj" fmla="?: 1 50000 w"/>
               <a:gd name="adj1" fmla="max 25000 ssd4"/>
               <a:gd name="adj2" fmla="pin 10000 ss 30000"/>"#,
        );
        let adjustments = parse_adjust_values(Some(&properties), extent);

        assert_eq!(adjustments.get("adj"), Some(&0.5));
        assert_eq!(adjustments.get("adj1"), Some(&0.25));
        assert_eq!(adjustments.get("adj2"), Some(&0.3));
    }

    #[test]
    fn leaves_unresolvable_adjustments_absent_for_preset_fallbacks() {
        let properties = adjustment_properties(
            r#"<a:gd name="adj" fmla="*/ missing 2 3"/>
               <a:gd name="adj1" fmla="unknown 20000"/>"#,
        );

        assert!(parse_adjust_values(Some(&properties), None).is_empty());
    }

    fn adjustment_properties(guides: &str) -> XmlElement {
        let limits = ParseLimits::default();
        let mut budget = ParseBudget::new(&limits);
        parse_xml(
            format!(
                r#"<p:spPr><a:prstGeom prst="roundRect"><a:avLst>{guides}</a:avLst></a:prstGeom></p:spPr>"#
            )
            .as_bytes(),
            "ppt/slides/slide1.xml",
            &mut budget,
        )
        .unwrap()
    }

    fn assert_guide_value(
        values: &BTreeMap<String, GuideValue>,
        name: &str,
        expected: f64,
        expected_power: f64,
    ) {
        let actual = values.get(name).unwrap();
        assert_eq!(actual.value, expected);
        assert_eq!(actual.extent_power, expected_power);
    }

    #[test]
    fn a_shadow_reads_its_scale_and_alignment() {
        let limits = ParseLimits::default();
        let mut budget = ParseBudget::new(&limits);
        let root = parse_xml(
            br#"<p:spPr><a:effectLst><a:outerShdw blurRad="63500" sx="102000" sy="98000" algn="ctr"><a:prstClr val="black"><a:alpha val="40000"/></a:prstClr></a:outerShdw></a:effectLst></p:spPr>"#,
            "ppt/slides/slide1.xml",
            &mut budget,
        )
        .unwrap();
        let shadow = parse_effects(&root).unwrap().outer_shadow.unwrap();
        assert!((shadow.scale_x - 1.02).abs() < 1e-9);
        assert!((shadow.scale_y - 0.98).abs() < 1e-9);
        assert_eq!(shadow.alignment, "ctr");

        let root = parse_xml(
            br#"<p:spPr><a:effectLst><a:outerShdw blurRad="1" sx="0" algn="bogus"><a:srgbClr val="000000"/></a:outerShdw></a:effectLst></p:spPr>"#,
            "ppt/slides/slide1.xml",
            &mut budget,
        )
        .unwrap();
        let shadow = parse_effects(&root).unwrap().outer_shadow.unwrap();
        assert_eq!((shadow.scale_x, shadow.scale_y), (0.0, 1.0));
        assert_eq!(shadow.alignment, "b");

        for (value, expected) in [
            ("-150000", -1.5),
            ("2147483647", 21474.83647),
            ("NaN", 1.0),
            ("inf", 1.0),
        ] {
            let xml = format!("<a:outerShdw sx=\"{value}\" sy=\"{value}\"/>");
            let root = parse_xml(xml.as_bytes(), "slide.xml", &mut budget).unwrap();
            assert_eq!(shadow_scale(&root, "sx"), expected);
            assert_eq!(shadow_scale(&root, "sy"), expected);
        }
    }

    #[test]
    fn an_outer_shadow_reaches_the_model_with_its_colour_and_geometry() {
        let limits = ParseLimits::default();
        let mut budget = ParseBudget::new(&limits);
        let root = parse_xml(
            br#"<p:sld><p:cSld><p:spTree><p:sp><p:nvSpPr><p:cNvPr id="2" name="Shadowed"/><p:nvPr/></p:nvSpPr><p:spPr><a:effectLst><a:outerShdw blurRad="25400" dist="38100" dir="2700000" rotWithShape="0"><a:schemeClr val="bg1"><a:lumMod val="50000"/><a:alpha val="40000"/></a:schemeClr></a:outerShdw></a:effectLst></p:spPr></p:sp><p:sp><p:nvSpPr><p:cNvPr id="3" name="Plain"/><p:nvPr/></p:nvSpPr><p:spPr><a:solidFill><a:srgbClr val="FF0000"/></a:solidFill></p:spPr></p:sp><p:sp><p:nvSpPr><p:cNvPr id="4" name="Hidden effects only"/><p:nvPr/></p:nvSpPr><p:spPr><a:extLst><a:ext uri="{909E8E84-426E-40DD-AFC4-6F175D3DCCD1}"><a14:hiddenEffects xmlns:a14="http://schemas.microsoft.com/office/drawing/2010/main"><a:effectLst><a:outerShdw blurRad="12700"><a:srgbClr val="000000"/></a:outerShdw></a:effectLst></a14:hiddenEffects></a:ext></a:extLst></p:spPr></p:sp></p:spTree></p:cSld></p:sld>"#,
            "ppt/slides/slide1.xml",
            &mut budget,
        )
        .unwrap();
        let data = common_slide_data(
            &root,
            &[],
            "ppt/slides/slide1.xml",
            &mut budget,
            ShapeElements::WithConnectors,
        )
        .unwrap();
        let effects_of = |node: &ShapeNode| match node {
            ShapeNode::Shape(shape) => shape.effects.clone(),
            _ => panic!("expected a shape"),
        };

        let shadow = effects_of(&data.shapes[0])
            .expect("the shape should have effects")
            .outer_shadow
            .expect("the effects should carry an outer shadow");
        assert_eq!(
            (shadow.blur_radius, shadow.distance, shadow.direction),
            (25_400, 38_100, 2_700_000)
        );
        assert!(!shadow.rotate_with_shape);
        let color = shadow.color.expect("the shadow should have a colour");
        assert_eq!(color.theme_color.as_deref(), Some("background1"));
        assert_eq!(
            color.transforms,
            vec![ColorTransform::LumMod(0.5), ColorTransform::Alpha(0.4)]
        );

        assert_eq!(effects_of(&data.shapes[1]), None);
        assert_eq!(effects_of(&data.shapes[2]), None);
    }
    #[test]
    fn empty_effect_lists_override_inherited_effects_and_defaults_stay_omitted() {
        let limits = ParseLimits::default();
        let mut budget = ParseBudget::new(&limits);
        let properties = parse_xml(
            br#"<a:spPr><a:effectLst/></a:spPr>"#,
            "slide.xml",
            &mut budget,
        )
        .unwrap();
        assert_eq!(parse_effects(&properties), Some(ShapeEffects::default()));
        let properties = parse_xml(br#"<a:spPr><a:effectLst><a:outerShdw><a:srgbClr val="FF0000"/></a:outerShdw></a:effectLst></a:spPr>"#, "slide.xml", &mut budget).unwrap();
        let shadow = parse_effects(&properties).unwrap().outer_shadow.unwrap();
        assert!(shadow.rotate_with_shape);
        assert_eq!(
            (shadow.blur_radius, shadow.distance, shadow.direction),
            (0, 0, 0)
        );
        let json = serde_json::to_value(&shadow).unwrap();
        for key in ["blurRadius", "distance", "direction", "rotateWithShape"] {
            assert!(json.get(key).is_none(), "{key}");
        }
        assert_eq!(serde_json::from_value::<OuterShadow>(json).unwrap(), shadow);
    }

    #[test]
    fn autonumber_start_presence_survives_parsing_and_default_serialization() {
        let limits = ParseLimits::default();
        let mut budget = ParseBudget::new(&limits);
        for (attribute, start_at, restart) in [
            ("", 1, false),
            (" startAt=\"1\"", 1, true),
            (" startAt=\"7\"", 7, true),
        ] {
            let xml = format!("<a:pPr><a:buAutoNum type=\"arabicPeriod\"{attribute}/></a:pPr>");
            let root = parse_xml(xml.as_bytes(), "text.xml", &mut budget).unwrap();
            let bullet = parse_paragraph_properties(Some(&root)).bullet.unwrap();
            assert_eq!(
                bullet,
                Bullet::AutoNumber {
                    scheme: "arabicPeriod".to_owned(),
                    start_at,
                    restart
                }
            );
            let json = serde_json::to_string(&bullet).unwrap();
            assert_eq!(serde_json::from_str::<Bullet>(&json).unwrap(), bullet);
            if !restart {
                assert_eq!(
                    json,
                    r#"{"type":"autoNumber","scheme":"arabicPeriod","startAt":1}"#
                );
            }
        }
    }

    #[test]
    fn a_paragraph_keeps_its_default_tab_size_and_sorted_tab_stops() {
        let shapes = slide_shapes(
            r#"<p:sp><p:nvSpPr><p:cNvPr id="2" name="Tabbed"/><p:nvPr/></p:nvSpPr><p:txBody><a:bodyPr/><a:p><a:pPr defTabSz="457200"><a:tabLst><a:tab pos="914400" algn="l"/><a:tab pos="457200" algn="l"/><a:tab pos="-1"/><a:tab pos="914400"/></a:tabLst></a:pPr><a:r><a:t>A</a:t></a:r></a:p></p:txBody></p:sp>"#,
            &ParseLimits::default(),
        )
        .unwrap();
        let ShapeNode::Shape(shape) = &shapes[0] else {
            panic!("expected shape");
        };
        let properties = &shape.text.as_ref().unwrap().paragraphs[0].properties;
        assert_eq!(properties.default_tab_size, Some(457_200));
        assert_eq!(
            properties.tab_stops.as_deref(),
            Some([457_200_i64, 914_400].as_slice())
        );
    }

    #[test]
    fn a_declared_empty_tab_list_is_not_an_absent_one() {
        let shapes = slide_shapes(
            r#"<p:sp><p:nvSpPr><p:cNvPr id="2" name="Empty"/><p:nvPr/></p:nvSpPr><p:txBody><a:bodyPr/><a:p><a:pPr><a:tabLst/></a:pPr><a:r><a:t>A</a:t></a:r></a:p><a:p><a:r><a:t>B</a:t></a:r></a:p></p:txBody></p:sp>"#,
            &ParseLimits::default(),
        )
        .unwrap();
        let ShapeNode::Shape(shape) = &shapes[0] else {
            panic!("expected shape");
        };
        let paragraphs = &shape.text.as_ref().unwrap().paragraphs;
        assert_eq!(paragraphs[0].properties.tab_stops.as_deref(), Some(&[][..]));
        assert_eq!(paragraphs[1].properties.tab_stops, None);
        assert_eq!(paragraphs[1].properties.default_tab_size, None);
    }

    fn slide_shapes(body: &str, limits: &ParseLimits) -> Result<Vec<ShapeNode>, PptxError> {
        let mut budget = ParseBudget::new(limits);
        let xml = format!("<p:sld><p:cSld><p:spTree>{body}</p:spTree></p:cSld></p:sld>");
        let root = parse_xml(xml.as_bytes(), "ppt/slides/slide1.xml", &mut budget).unwrap();
        common_slide_data(
            &root,
            &[],
            "ppt/slides/slide1.xml",
            &mut budget,
            ShapeElements::WithConnectors,
        )
        .map(|data| data.shapes)
    }

    fn shape_names(shapes: &[ShapeNode]) -> Vec<&str> {
        shapes
            .iter()
            .map(|shape| match shape {
                ShapeNode::Shape(shape) => shape.base.name.as_str(),
                ShapeNode::Picture(picture) => picture.base.name.as_str(),
                ShapeNode::GraphicFrame(frame) => frame.base.name.as_str(),
                ShapeNode::Group(group) => group.base.name.as_str(),
            })
            .collect()
    }

    fn sp(name: &str) -> String {
        format!(
            r#"<p:sp><p:nvSpPr><p:cNvPr id="2" name="{name}"/><p:nvPr/></p:nvSpPr><p:spPr/></p:sp>"#
        )
    }

    #[test]
    fn an_unsupported_choice_falls_back_to_the_shapes_the_fallback_holds() {
        let control = sp("control");
        let choice = sp("choice");
        let fallback = sp("fallback");
        let shapes = slide_shapes(
            &format!(
                r#"{control}<mc:AlternateContent><mc:Choice xmlns:p14="http://schemas.microsoft.com/office/powerpoint/2010/main" Requires="p14">{choice}</mc:Choice><mc:Fallback>{fallback}<p:pic><p:nvPicPr><p:cNvPr id="5" name="fallback-picture"/></p:nvPicPr></p:pic></mc:Fallback></mc:AlternateContent>"#
            ),
            &ParseLimits::default(),
        )
        .unwrap();

        assert_eq!(
            shape_names(&shapes),
            ["control", "fallback", "fallback-picture"]
        );
    }

    #[test]
    fn a_choice_this_parser_supports_wins_over_the_fallback() {
        let choice = sp("choice");
        let fallback = sp("fallback");
        let shapes = slide_shapes(
            &format!(
                r#"<mc:AlternateContent><mc:Choice xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main" Requires="p">{choice}</mc:Choice><mc:Fallback>{fallback}</mc:Fallback></mc:AlternateContent>"#
            ),
            &ParseLimits::default(),
        )
        .unwrap();

        assert_eq!(shape_names(&shapes), ["choice"]);
    }

    #[test]
    fn an_alternate_content_without_a_readable_branch_is_skipped() {
        let control = sp("control");
        let choice = sp("choice");
        for body in [
            "<mc:AlternateContent/>".to_owned(),
            "<mc:AlternateContent>text</mc:AlternateContent>".to_owned(),
            format!(
                r#"<mc:AlternateContent><mc:Choice Requires="p14">{choice}</mc:Choice></mc:AlternateContent>"#
            ),
            format!(
                r#"<mc:AlternateContent><mc:Choice>{choice}</mc:Choice></mc:AlternateContent>"#
            ),
            "<mc:AlternateContent><mc:Fallback/></mc:AlternateContent>".to_owned(),
        ] {
            let shapes =
                slide_shapes(&format!("{control}{body}"), &ParseLimits::default()).unwrap();
            assert_eq!(shape_names(&shapes), ["control"], "{body}");
        }
    }

    #[test]
    fn shapes_inside_an_alternate_content_are_charged_to_the_shape_budget() {
        let control = sp("control");
        let fallback = sp("fallback");
        let limits = ParseLimits {
            max_shapes: 1,
            ..ParseLimits::default()
        };
        let error = slide_shapes(
            &format!(
                r#"{control}<mc:AlternateContent><mc:Fallback>{fallback}</mc:Fallback></mc:AlternateContent>"#
            ),
            &limits,
        )
        .unwrap_err();

        assert!(matches!(
            error,
            PptxError::ResourceLimit { kind: "shapes", .. }
        ));
    }
}
