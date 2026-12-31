//! Moves source shapes into and out of groups without losing what they took
//! from the element they leave.

use std::collections::{BTreeMap, HashSet};

use crate::inventory::has_omitted_drawings;
use crate::model::{PptxPackage, ShapeElements};
use crate::slide_splice::collect_used;
use crate::write::{
    GroupAdd, Prefixes, ShapeSlot, ShapeWrite, element_at_path, group_transform, non_visual,
    shape_slots,
};
use crate::xml::{ParseBudget, ParseLimits, XmlElement, XmlNode, parse_xml};

/// Source shapes taken from their level, by the parser's path to them.
pub(crate) type MovedShapes = BTreeMap<Vec<usize>, MovedShape>;

pub(crate) struct MovedShape {
    pub(crate) node: XmlNode,
    /// From `node` to the shape, non-empty inside an `mc:AlternateContent`.
    pub(crate) path: Vec<usize>,
}

struct Located {
    shape: MovedShape,
    id: Option<String>,
}

/// Takes the shapes that change level, and tells the ids of those that go into a new group.
pub(crate) fn take_moved_shapes(
    tree: &mut XmlElement,
    writes: &[ShapeWrite],
    elements: ShapeElements,
) -> Result<(MovedShapes, HashSet<String>), String> {
    let mut paths = Vec::new();
    moved_paths(writes, false, &mut paths);
    let mut moved = MovedShapes::new();
    let mut grouped_ids = HashSet::new();
    for (path, grouped) in &paths {
        let (path, grouped) = (*path, *grouped);
        let found = locate(tree, path, elements)
            .ok_or_else(|| format!("shape path {path:?} is not available"))?;
        if grouped {
            grouped_ids.extend(found.id);
        }
        if moved.insert(path.to_vec(), found.shape).is_some() {
            return Err(format!("shape path {path:?} was already written"));
        }
    }
    for (path, _) in paths {
        drop_twin(tree, path, elements);
    }
    Ok((moved, grouped_ids))
}

fn moved_paths<'a>(writes: &'a [ShapeWrite], grouped: bool, out: &mut Vec<(&'a [usize], bool)>) {
    for write in writes {
        match write {
            ShapeWrite::Move { source_path, patch } => {
                out.push((source_path, grouped));
                moved_paths(&patch.children, false, out);
            }
            ShapeWrite::Patch { patch, .. } => moved_paths(&patch.children, false, out),
            ShapeWrite::Group(group) => moved_paths(&group.children, true, out),
            ShapeWrite::Keep { .. } | ShapeWrite::Add(_) => {}
        }
    }
}

/// What a shape takes from the elements around it.
#[derive(Default)]
struct Surroundings {
    attributes: BTreeMap<String, String>,
    fill: Option<XmlElement>,
}

impl Surroundings {
    fn enter(&mut self, element: &XmlElement) {
        self.attributes.extend(
            element
                .attributes
                .iter()
                .filter(|(name, _)| {
                    name.as_str() == "xmlns"
                        || name.starts_with("xmlns:")
                        || name.ends_with(":Ignorable")
                })
                .map(|(name, value)| (name.clone(), value.clone())),
        );
        if element.local_name() == "grpSp"
            && let Some(fill) = element.child("grpSpPr").and_then(own_fill)
            && fill.local_name() != "grpFill"
        {
            self.fill = Some(fill.clone());
        }
    }

    fn carry(&self, element: &mut XmlElement) {
        let mut used = HashSet::new();
        collect_used(element, &mut used);
        for (name, value) in &self.attributes {
            if !name.ends_with(":Ignorable") || element.attributes.contains_key(name) {
                continue;
            }
            let ignored: Vec<&str> = value
                .split_ascii_whitespace()
                .filter(|prefix| used.contains(*prefix))
                .collect();
            if !ignored.is_empty() {
                element.set_attribute(name.clone(), ignored.join(" "));
            }
        }
        used.clear();
        collect_used(element, &mut used);
        collect_named(element, &mut used);
        for (name, value) in &self.attributes {
            let needed = name == "xmlns"
                || name
                    .strip_prefix("xmlns:")
                    .is_some_and(|prefix| used.contains(prefix));
            if needed && !element.attributes.contains_key(name) {
                element.set_attribute(name.clone(), value.clone());
            }
        }
    }
}

/// Adds the prefixes that markup compatibility attributes name in their values.
fn collect_named(element: &XmlElement, used: &mut HashSet<String>) {
    for (name, value) in &element.attributes {
        let names = name == "Requires"
            || [":Ignorable", ":MustUnderstand", ":ProcessContent"]
                .iter()
                .any(|suffix| name.ends_with(suffix));
        if names {
            used.extend(
                value
                    .split_ascii_whitespace()
                    .filter_map(|name| name.split(':').next())
                    .map(str::to_owned),
            );
        }
    }
    for child in element.child_elements() {
        collect_named(child, used);
    }
}

fn locate(tree: &XmlElement, path: &[usize], elements: ShapeElements) -> Option<Located> {
    let (last, parents) = path.split_last()?;
    let mut parent = tree;
    let mut around = Surroundings::default();
    for index in parents {
        let (outer, inner) = source_shape(parent, *index, elements)?;
        let mut current = outer;
        around.enter(current);
        for step in inner {
            current = child_at(current, step)?;
            around.enter(current);
        }
        parent = current;
    }
    let (outer, mut inner) = source_shape(parent, *last, elements)?;
    let mut node = outer.clone();
    isolate(&mut node, &mut inner);
    if let Some(fill) = &around.fill {
        give_group_fill(&mut node, fill);
    }
    around.carry(&mut node);
    let mut node = XmlNode::Element(node);
    let id = shape_id(element_at_path(&mut node, &inner)?);
    Some(Located {
        shape: MovedShape { node, path: inner },
        id,
    })
}

/// Removes a moved shape from the `mc:AlternateContent` branches that are not read.
fn drop_twin(tree: &mut XmlElement, path: &[usize], elements: ShapeElements) {
    let Some((last, parents)) = path.split_last() else {
        return;
    };
    let mut parent = tree;
    for index in parents {
        let Some(slot) = nth_slot(parent, *index, elements) else {
            return;
        };
        let Some(element) = element_at_path(&mut parent.children[slot.position], &slot.path) else {
            return;
        };
        parent = element;
    }
    let Some(slot) = nth_slot(parent, *last, elements) else {
        return;
    };
    let [branch, _, ..] = slot.path.as_slice() else {
        return;
    };
    let node = &mut parent.children[slot.position];
    let Some(id) = element_at_path(node, &slot.path).and_then(|shape| shape_id(shape)) else {
        return;
    };
    let XmlNode::Element(alternate) = node else {
        return;
    };
    for (index, child) in alternate.children.iter_mut().enumerate() {
        if index != *branch
            && let XmlNode::Element(other) = child
        {
            other.children.retain(|node| {
                !matches!(node, XmlNode::Element(twin) if shape_id(twin).as_ref() == Some(&id))
            });
        }
    }
}

fn nth_slot(parent: &XmlElement, index: usize, elements: ShapeElements) -> Option<ShapeSlot> {
    shape_slots(parent.children.iter().map(Some), elements)
        .into_iter()
        .nth(index)
}

fn child_at(element: &XmlElement, index: usize) -> Option<&XmlElement> {
    match element.children.get(index)? {
        XmlNode::Element(child) => Some(child),
        XmlNode::Text(_) => None,
    }
}

fn source_shape(
    parent: &XmlElement,
    index: usize,
    elements: ShapeElements,
) -> Option<(&XmlElement, Vec<usize>)> {
    let slot = nth_slot(parent, index, elements)?;
    Some((child_at(parent, slot.position)?, slot.path))
}

pub(crate) fn shape_id(shape: &XmlElement) -> Option<String> {
    non_visual(shape)?
        .child("cNvPr")?
        .attribute("id")
        .map(str::to_owned)
}

fn is_drawing(node: &XmlNode) -> bool {
    matches!(node, XmlNode::Element(element)
        if ShapeElements::WithConnectors.contains(element.local_name())
            || matches!(element.local_name(), "contentPart" | "AlternateContent"))
}

/// Leaves only the shape at `path` in an `mc:AlternateContent` that wraps several.
fn isolate(alternate: &mut XmlElement, path: &mut [usize]) {
    let [branch, child, rest @ ..] = path else {
        return;
    };
    let Some(XmlNode::Element(read)) = alternate.children.get_mut(*branch) else {
        return;
    };
    if let Some(XmlNode::Element(nested)) = read.children.get_mut(*child) {
        isolate(nested, rest);
    }
    if read.children.iter().filter(|node| is_drawing(node)).count() < 2 {
        return;
    }
    let id = match read.children.get(*child) {
        Some(XmlNode::Element(shape)) => shape_id(shape),
        _ => None,
    };
    let position = read.children[..*child]
        .iter()
        .filter(|node| !is_drawing(node))
        .count();
    let mut index = 0;
    read.children.retain(|node| {
        index += 1;
        index - 1 == *child || !is_drawing(node)
    });
    *child = position;
    for (index, node) in alternate.children.iter_mut().enumerate() {
        if index != *branch
            && let XmlNode::Element(other) = node
        {
            other.children.retain(|node| {
                !is_drawing(node)
                    || matches!(node, XmlNode::Element(twin) if id.is_some() && shape_id(twin) == id)
            });
        }
    }
}

fn own_fill(properties: &XmlElement) -> Option<&XmlElement> {
    properties.child_elements().find(|child| {
        matches!(
            child.local_name(),
            "noFill" | "solidFill" | "gradFill" | "blipFill" | "pattFill" | "grpFill"
        )
    })
}

/// Whether `element` draws with the fill of a group around it.
fn uses_group_fill(element: &XmlElement) -> bool {
    match element.local_name() {
        "sp" | "pic" | "cxnSp" => element
            .child("spPr")
            .and_then(own_fill)
            .is_some_and(|fill| fill.local_name() == "grpFill"),
        "grpSp" => match element.child("grpSpPr").and_then(own_fill) {
            Some(fill) if fill.local_name() != "grpFill" => false,
            _ => element.child_elements().any(uses_group_fill),
        },
        "AlternateContent" | "Choice" | "Fallback" => element.child_elements().any(uses_group_fill),
        _ => false,
    }
}

fn give_group_fill(element: &mut XmlElement, fill: &XmlElement) {
    if !uses_group_fill(element) {
        return;
    }
    let container = match element.local_name() {
        "grpSp" => "grpSpPr",
        "sp" | "pic" | "cxnSp" => "spPr",
        _ => {
            for child in &mut element.children {
                if let XmlNode::Element(child) = child {
                    give_group_fill(child, fill);
                }
            }
            return;
        }
    };
    let Some(properties) = element.child_mut(container) else {
        return;
    };
    let named = |local: &str| {
        properties
            .children
            .iter()
            .position(|node| matches!(node, XmlNode::Element(child) if child.local_name() == local))
    };
    let fill = XmlNode::Element(fill.clone());
    match (named("grpFill"), named("xfrm")) {
        (Some(index), _) => properties.children[index] = fill,
        (None, Some(index)) => properties.children.insert(index + 1, fill),
        (None, None) => properties.children.insert(0, fill),
    }
}

/// An empty `p:grpSp`; its shapes are written into it afterwards.
pub(crate) fn group_element(add: &GroupAdd, id: u32, prefixes: &Prefixes) -> XmlElement {
    let mut common = XmlElement::new(prefixes.presentation("cNvPr"))
        .with_attribute("id", id.to_string())
        .with_attribute("name", add.name.clone());
    for (name, value) in [("descr", &add.description), ("title", &add.title)] {
        if let Some(value) = value {
            common.set_attribute(name, value.clone());
        }
    }
    if add.hidden {
        common.set_attribute("hidden", "1");
    }
    XmlElement::new(prefixes.presentation("grpSp"))
        .with_child(
            XmlElement::new(prefixes.presentation("nvGrpSpPr"))
                .with_child(common)
                .with_child(XmlElement::new(prefixes.presentation("cNvGrpSpPr")))
                .with_child(XmlElement::new(prefixes.presentation("nvPr"))),
        )
        .with_child(
            XmlElement::new(prefixes.presentation("grpSpPr"))
                .with_child(group_transform(add, prefixes)),
        )
}

/// What the file says about grouping one of its shapes.
#[derive(Clone, Copy, Debug, Default, PartialEq, Eq)]
pub struct GroupingLimits {
    /// Locked against grouping.
    pub no_group: bool,
    /// Locked against ungrouping.
    pub no_ungroup: bool,
    /// Has another version for programs that cannot read this one.
    pub alternate: bool,
    /// Spreads a gradient, picture or pattern over its shapes.
    pub shared_fill: bool,
    /// Has an effect of its own, such as a shadow around the whole group.
    pub effects: bool,
    /// Holds a drawing the model does not represent, such as ink.
    pub omitted: bool,
}

/// Reads the [`GroupingLimits`] of a slide part's shapes.
pub struct GroupingReader {
    root: XmlElement,
    elements: ShapeElements,
}

impl GroupingReader {
    pub fn open(package: &PptxPackage, slide_part_path: &str) -> Option<Self> {
        let limits = ParseLimits::default();
        let bytes = package.part_bytes(slide_part_path)?;
        Some(Self {
            root: parse_xml(bytes, slide_part_path, &mut ParseBudget::new(&limits)).ok()?,
            elements: package.shape_elements,
        })
    }

    /// Of the shape at the parser's `path`, one ordinal per level.
    pub fn limits(&self, path: &[usize]) -> Option<GroupingLimits> {
        let mut shape = self.root.child("cSld")?.child("spTree")?;
        let mut alternate = false;
        for index in path {
            let (outer, inner) = source_shape(shape, *index, self.elements)?;
            alternate = !inner.is_empty();
            shape = outer;
            for step in inner {
                shape = child_at(shape, step)?;
            }
        }
        Some(read_limits(shape, alternate, self.elements))
    }

    /// The ids of the shapes with another version for programs that cannot read this one.
    pub fn alternates(&self) -> HashSet<u32> {
        let versions = self.root.descendants_named("AlternateContent").into_iter();
        versions
            .flat_map(|versions| versions.descendants_named("cNvPr"))
            .filter_map(|properties| properties.attribute("id")?.parse().ok())
            .filter(|id| *id != 0)
            .collect()
    }
}

fn read_limits(shape: &XmlElement, alternate: bool, elements: ShapeElements) -> GroupingLimits {
    let locked = |name: &str| {
        non_visual(shape)
            .into_iter()
            .flat_map(XmlElement::child_elements)
            .flat_map(XmlElement::child_elements)
            .filter(|child| child.local_name().ends_with("Locks"))
            .any(|locks| matches!(locks.attribute(name), Some("1" | "true")))
    };
    let properties = shape.child("grpSpPr");
    let spread = properties
        .and_then(own_fill)
        .is_some_and(|fill| matches!(fill.local_name(), "gradFill" | "blipFill" | "pattFill"));
    GroupingLimits {
        no_group: locked("noGrp"),
        no_ungroup: locked("noUngrp"),
        alternate,
        shared_fill: spread && shape.child_elements().any(uses_group_fill),
        effects: properties.is_some_and(|properties| {
            properties.child_elements().any(|child| {
                matches!(child.local_name(), "effectLst" | "effectDag" | "scene3d")
                    && child.child_elements().next().is_some()
            })
        }),
        omitted: shape.local_name() == "grpSp" && has_omitted_drawings(shape, elements),
    }
}
