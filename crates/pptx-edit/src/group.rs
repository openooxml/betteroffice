//! Grouping and ungrouping of a slide's shapes.

use std::collections::HashSet;

use pptx_parse::{GraphicFrameData, GroupingReader, PptxPackage, ShapeNode};
use yrs::types::map::MapPrelim;
use yrs::{Array, Map, Transact};

use crate::deck::{
    CHILD_FRAME, GROUP_ID, clean_shape_order, insert_json, raise_schema_version, required_map,
    shape_ref, slide_ref, slide_shape_order, slide_snapshot, string_array, validate_shape_rect,
};
use crate::inherit::node_transform;
use crate::staging::HOST_ORIGIN;
use crate::undo::Regrouping;
use crate::{
    DeckSession, EditCtx, EditError, EditOrigin, EditResult, SHAPES, ShapeKind, ShapeReceipt,
    ShapeRect, ShapeSnapshot, SlideSnapshot, UngroupReceipt,
};

const MAX_GROUP_DEPTH: usize = 32;
const OLE_URI: &str = "/presentationml/2006/ole";
/// How far two scales may differ before a turned shape would be sheared.
const SCALE_TOLERANCE: f64 = 0.001;

/// The shapes of a new group in paint order, and the rectangle around them.
pub(crate) struct GroupPlan {
    pub shape_ids: Vec<String>,
    pub rect: ShapeRect,
    pub name: String,
}

/// Where a shape lies once its group is gone.
#[derive(Clone, Debug, PartialEq)]
pub(crate) struct Placement {
    pub shape_id: String,
    pub rect: ShapeRect,
    pub rotation_deg: f64,
    pub flip_h: bool,
    pub flip_v: bool,
}

impl Placement {
    /// Whether the shape says the same of itself without its group.
    fn keeps(&self, shape: &ShapeSnapshot) -> bool {
        let rect = (self.rect.x, self.rect.y, self.rect.width, self.rect.height);
        rect == (shape.x, shape.y, shape.width, shape.height)
            && self.rotation_deg == shape.rotation_deg
            && (self.flip_h, self.flip_v) == (shape.flip_h, shape.flip_v)
    }
}

fn refused(message: impl Into<String>) -> EditError {
    EditError::InvalidGeometry(message.into())
}

fn nested_in<'a>(shapes: &'a [ShapeSnapshot], id: &str) -> Option<&'a ShapeSnapshot> {
    shapes.iter().find_map(|shape| {
        if shape.id == id {
            Some(shape)
        } else {
            nested_in(&shape.children, id)
        }
    })
}

fn count(shapes: &[ShapeSnapshot]) -> usize {
    shapes.iter().map(|shape| 1 + count(&shape.children)).sum()
}

fn depth(shape: &ShapeSnapshot) -> usize {
    1 + shape.children.iter().map(depth).max().unwrap_or_default()
}

fn top_level<'a>(slide: &'a SlideSnapshot, id: &str) -> EditResult<&'a ShapeSnapshot> {
    if let Some(shape) = slide.shapes.iter().find(|shape| shape.id == id) {
        return Ok(shape);
    }
    Err(match nested_in(&slide.shapes, id) {
        Some(_) => refused(format!("shape {id} is inside a group")),
        None => EditError::ShapeNotFound(id.to_owned()),
    })
}

/// The parser's path to the source shape `shape` was seeded from.
pub(crate) fn source_path(slide_id: &str, shape: &ShapeSnapshot) -> Option<Vec<usize>> {
    if shape.source_id == 0 {
        return None;
    }
    shape
        .id
        .strip_prefix(slide_id)?
        .strip_prefix(":shape:")?
        .split('.')
        .map(|segment| segment.parse().ok())
        .collect()
}

pub(crate) fn source_node<'a>(
    nodes: &'a [ShapeNode],
    slide_id: &str,
    shape: &ShapeSnapshot,
) -> Option<&'a ShapeNode> {
    let path = source_path(slide_id, shape)?;
    let (last, parents) = path.split_last()?;
    let mut level = nodes;
    for index in parents {
        level = match level.get(*index)? {
            ShapeNode::Group(group) => &group.children,
            _ => return None,
        };
    }
    level.get(*last).filter(|node| node.id() == shape.source_id)
}

fn reader(package: &PptxPackage, slide: &SlideSnapshot) -> Option<GroupingReader> {
    GroupingReader::open(package, slide.source_part_path.as_deref()?)
}

/// The upright rectangle around a shape as it is drawn.
fn drawn_bounds(shape: &ShapeSnapshot) -> [f64; 4] {
    let (width, height) = (shape.width as f64, shape.height as f64);
    let (x, y) = (shape.x as f64, shape.y as f64);
    let (sin, cos) = turn(shape.rotation_deg);
    let half_width = (width * cos.abs() + height * sin.abs()) / 2.0;
    let half_height = (width * sin.abs() + height * cos.abs()) / 2.0;
    let (center_x, center_y) = (x + width / 2.0, y + height / 2.0);
    [
        center_x - half_width,
        center_y - half_height,
        center_x + half_width,
        center_y + half_height,
    ]
}

/// Sine and cosine, exact for quarter turns.
fn turn(degrees: f64) -> (f64, f64) {
    let degrees = degrees.rem_euclid(360.0);
    if degrees == 0.0 {
        (0.0, 1.0)
    } else if degrees == 90.0 {
        (1.0, 0.0)
    } else if degrees == 180.0 {
        (0.0, -1.0)
    } else if degrees == 270.0 {
        (-1.0, 0.0)
    } else {
        degrees.to_radians().sin_cos()
    }
}

pub(crate) fn plan_group(
    package: &PptxPackage,
    slide: &SlideSnapshot,
    shape_ids: &[String],
) -> EditResult<GroupPlan> {
    let wanted: HashSet<&str> = shape_ids.iter().map(String::as_str).collect();
    if wanted.len() != shape_ids.len() {
        return Err(refused("a shape is listed twice"));
    }
    if wanted.len() < 2 {
        return Err(refused("a group needs at least two shapes"));
    }
    let mut source = None;
    for id in shape_ids {
        let shape = top_level(slide, id)?;
        let name = &shape.name;
        if shape.placeholder.is_some() {
            return Err(refused(format!(
                "{name:?} is a placeholder and cannot be grouped"
            )));
        }
        match &shape.graphic {
            Some(GraphicFrameData::Table(_)) => {
                return Err(refused(format!(
                    "{name:?} is a table and cannot be grouped"
                )));
            }
            Some(GraphicFrameData::Unknown { uri: Some(uri), .. }) if uri.ends_with(OLE_URI) => {
                return Err(refused(format!(
                    "{name:?} is an embedded object and cannot be grouped"
                )));
            }
            _ => {}
        }
        if shape.width <= 0 && shape.height <= 0 {
            return Err(refused(format!(
                "{name:?} has no size and cannot be grouped"
            )));
        }
        if depth(shape) >= MAX_GROUP_DEPTH {
            return Err(refused(format!(
                "groups can be nested {MAX_GROUP_DEPTH} levels deep"
            )));
        }
        if let Some(path) = source_path(&slide.id, shape)
            && source
                .get_or_insert_with(|| reader(package, slide))
                .as_ref()
                .and_then(|reader| reader.limits(&path))
                .is_some_and(|limits| limits.no_group)
        {
            return Err(refused(format!("{name:?} is locked against grouping")));
        }
    }
    let members: Vec<&ShapeSnapshot> = slide
        .shapes
        .iter()
        .filter(|shape| wanted.contains(shape.id.as_str()))
        .collect();
    let around = members
        .iter()
        .map(|shape| drawn_bounds(shape))
        .reduce(|a, b| {
            [
                a[0].min(b[0]),
                a[1].min(b[1]),
                a[2].max(b[2]),
                a[3].max(b[3]),
            ]
        })
        .expect("at least two shapes");
    let settled = |value: f64| (value * 1_000.0).round() / 1_000.0;
    let (left, top) = (settled(around[0]).floor(), settled(around[1]).floor());
    let rect = ShapeRect {
        x: left as i64,
        y: top as i64,
        width: ((settled(around[2]).ceil() - left) as i64).max(1),
        height: ((settled(around[3]).ceil() - top) as i64).max(1),
    };
    validate_shape_rect(rect, false)?;
    Ok(GroupPlan {
        shape_ids: members.iter().map(|shape| shape.id.clone()).collect(),
        rect,
        name: format!("Group {}", count(&slide.shapes) + 1),
    })
}

/// The rectangle a group's shapes are placed in.
fn child_frame(source: &[ShapeNode], slide_id: &str, group: &ShapeSnapshot) -> ShapeRect {
    group.child_frame.unwrap_or_else(|| {
        let transform = source_node(source, slide_id, group)
            .map(node_transform)
            .cloned()
            .unwrap_or_default();
        ShapeRect {
            x: transform.child_x.unwrap_or_default(),
            y: transform.child_y.unwrap_or_default(),
            width: transform.child_width.unwrap_or(transform.width),
            height: transform.child_height.unwrap_or(transform.height),
        }
    })
}

fn not_open(name: &str) -> EditError {
    refused(format!(
        "{name:?} comes from a file that is not open here, so what ungrouping would lose is not known"
    ))
}

pub(crate) fn plan_ungroup(
    package: &PptxPackage,
    slide: &SlideSnapshot,
    shape_id: &str,
) -> EditResult<Vec<Placement>> {
    let group = top_level(slide, shape_id)?;
    let name = &group.name;
    if group.kind != ShapeKind::Group {
        return Err(refused(format!("{name:?} is not a group")));
    }
    if group.children.is_empty() {
        return Err(refused(format!("{name:?} has no shapes to ungroup")));
    }
    if group.hidden {
        return Err(refused(format!(
            "{name:?} is hidden; ungrouping would show its shapes"
        )));
    }
    let reader = reader(package, slide);
    let limits = source_path(&slide.id, group).and_then(|path| reader.as_ref()?.limits(&path));
    let Some(limits) = limits.or((group.source_id == 0).then(Default::default)) else {
        return Err(not_open(name));
    };
    let blocked = [
        (limits.no_ungroup, "is locked against ungrouping"),
        (
            limits.alternate,
            "has a second version for older programs and cannot be ungrouped",
        ),
        (
            limits.shared_fill,
            "spreads one fill over its shapes, which would be lost by ungrouping",
        ),
        (
            limits.effects,
            "has an effect of its own, which would be lost by ungrouping",
        ),
        (
            limits.omitted,
            "holds a drawing that would be lost by ungrouping, such as ink",
        ),
    ];
    if let Some((_, reason)) = blocked.iter().find(|(applies, _)| *applies) {
        return Err(refused(format!("{name:?} {reason}")));
    }
    let source = package
        .slides
        .iter()
        .find(|source| Some(&source.part_path) == slide.source_part_path.as_ref())
        .map(|source| source.shapes.as_slice())
        .unwrap_or_default();
    let frame = child_frame(source, &slide.id, group);
    let scale = |drawn: i64, child: i64| {
        if child > 0 {
            drawn as f64 / child as f64
        } else {
            1.0
        }
    };
    let (scale_x, scale_y) = (
        scale(group.width, frame.width),
        scale(group.height, frame.height),
    );
    let stretched = (scale_x - scale_y).abs() > SCALE_TOLERANCE * scale_x.abs().max(scale_y.abs());
    let turned = group.rotation_deg.rem_euclid(360.0) != 0.0 || group.flip_h || group.flip_v;
    let (sin, cos) = turn(group.rotation_deg);
    let center = (
        group.x as f64 + group.width as f64 / 2.0,
        group.y as f64 + group.height as f64 / 2.0,
    );
    let mirrored = group.flip_h != group.flip_v;
    let placements = group
        .children
        .iter()
        .map(|child| {
            if stretched && child.rotation_deg.rem_euclid(180.0) != 0.0 {
                return Err(refused(format!(
                    "{name:?} is stretched and {:?} in it is turned, so ungrouping would distort it",
                    child.name
                )));
            }
            if turned && child.kind == ShapeKind::GraphicFrame {
                return Err(refused(format!(
                    "{name:?} is turned or flipped, which {:?} in it cannot be",
                    child.name
                )));
            }
            let width = child.width as f64 * scale_x;
            let height = child.height as f64 * scale_y;
            let mut dx = group.x as f64 + (child.x - frame.x) as f64 * scale_x + width / 2.0
                - center.0;
            let mut dy = group.y as f64 + (child.y - frame.y) as f64 * scale_y + height / 2.0
                - center.1;
            if group.flip_h {
                dx = -dx;
            }
            if group.flip_v {
                dy = -dy;
            }
            let rect = ShapeRect {
                x: (center.0 + dx * cos - dy * sin - width / 2.0).round() as i64,
                y: (center.1 + dx * sin + dy * cos - height / 2.0).round() as i64,
                width: width.round() as i64,
                height: height.round() as i64,
            };
            if child.width > 0 || child.height > 0 {
                validate_shape_rect(rect, true)?;
            }
            let own = if mirrored {
                -child.rotation_deg
            } else {
                child.rotation_deg
            };
            Ok(Placement {
                shape_id: child.id.clone(),
                rect,
                rotation_deg: if turned {
                    ((group.rotation_deg + own) * 60_000.0)
                        .round()
                        .rem_euclid(21_600_000.0)
                        / 60_000.0
                } else {
                    child.rotation_deg
                },
                flip_h: child.flip_h != group.flip_h,
                flip_v: child.flip_v != group.flip_v,
            })
        })
        .collect::<EditResult<Vec<_>>>()?;
    let mut moved = group
        .children
        .iter()
        .zip(&placements)
        .filter(|(child, placement)| child.source_id != 0 && !placement.keeps(child))
        .peekable();
    // only the version read here is written anew; the other one is placed by the group alone
    if moved.peek().is_some() {
        let Some(reader) = reader else {
            return Err(not_open(name));
        };
        let alternates = reader.alternates();
        if let Some((child, _)) = moved.find(|(child, _)| alternates.contains(&child.source_id)) {
            return Err(refused(format!(
                "{:?} in {name:?} has a second version for older programs, which ungrouping would leave behind",
                child.name
            )));
        }
    }
    Ok(placements)
}

impl DeckSession {
    /// Peers on the previous release would save shapes that changed level without what they do
    /// not know of them, or could not save the deck.
    fn refuse_when_shared(&self) -> EditResult<()> {
        if self.is_collaborative() {
            return Err(EditError::CollaborativeStructureOperation);
        }
        Ok(())
    }

    /// The deck asks for this release from now on. A stage leaves the mark in the document to
    /// the session that adopts it.
    pub(crate) fn raise_version(&self) -> EditResult<()> {
        self.newer.set(true);
        if self.staged {
            return Ok(());
        }
        raise_schema_version(&mut self.doc.transact_mut_with(HOST_ORIGIN))?;
        Ok(())
    }

    /// Notes a regrouping for its undo step. Outside the undo history it drops the undo and redo
    /// steps it has overwritten, which would put a shape back to a place on the level it has left;
    /// a stage keeps it for the session that adopts it.
    pub(crate) fn settle_regrouped(&self, regrouping: Regrouping, tracked: bool) -> EditResult<()> {
        if self.staged {
            let mut regrouped = self.regrouped.borrow_mut();
            regrouped.get_or_insert_default().push(regrouping);
        } else if tracked {
            self.undo.borrow_mut().track_regrouping(regrouping);
        } else {
            let mut undo = self.undo.borrow_mut();
            undo.drop_regroupings(&self.doc, regrouping)?;
        }
        Ok(())
    }

    /// Groups two or more shapes of a slide, on the layer of the topmost one.
    pub fn group_shapes(
        &self,
        context: &EditCtx,
        slide_id: &str,
        shape_ids: &[String],
    ) -> EditResult<ShapeReceipt> {
        self.refuse_when_shared()?;
        let plan = {
            let txn = self.doc.transact();
            let slide = slide_snapshot(&txn, &self.package, slide_id)?;
            plan_group(&self.package, &slide, shape_ids)?
        };
        self.automatic_undo_barrier();
        self.regrouped.borrow_mut().get_or_insert_default();
        self.raise_version()?;
        let group_id = self.next_id("shape");
        let mut txn = self.transact_for(context);
        let order = slide_shape_order(&slide_ref(&txn, slide_id)?, &txn)?;
        let ids = clean_shape_order(&order, &mut txn)?;
        let members: HashSet<&str> = plan.shape_ids.iter().map(String::as_str).collect();
        let positions: Vec<u32> = ids
            .iter()
            .enumerate()
            .filter(|(_, id)| members.contains(id.as_str()))
            .map(|(index, _)| index as u32)
            .collect();
        let index = positions
            .last()
            .map(|top| top + 1 - positions.len() as u32)
            .ok_or_else(|| EditError::ShapeNotFound(group_id.clone()))?;
        for position in positions.into_iter().rev() {
            order.remove(&mut txn, position);
        }
        let shapes = required_map(&txn, SHAPES)?;
        let group = shapes.insert(&mut txn, group_id.as_str(), MapPrelim::default());
        group.insert(&mut txn, "id", group_id.as_str());
        group.insert(&mut txn, "sourceId", 0_f64);
        group.insert(&mut txn, "kind", "group");
        group.insert(&mut txn, "geometry", "group");
        group.insert(&mut txn, "name", plan.name.as_str());
        group.insert(&mut txn, "x", plan.rect.x as f64);
        group.insert(&mut txn, "y", plan.rect.y as f64);
        group.insert(&mut txn, "width", plan.rect.width as f64);
        group.insert(&mut txn, "height", plan.rect.height as f64);
        group.insert(&mut txn, "rotationDeg", 0_f64);
        group.insert(&mut txn, "flipH", false);
        group.insert(&mut txn, "flipV", false);
        insert_json(&group, &mut txn, CHILD_FRAME, Some(&plan.rect))?;
        group.insert(&mut txn, "textStories", string_array(&[]));
        group.insert(&mut txn, "children", string_array(&plan.shape_ids));
        order.insert(&mut txn, index, group_id.as_str());
        let earlier = txn.insert_set().merge(txn.delete_set());
        for shape_id in &plan.shape_ids {
            shape_ref(&txn, shape_id)?.insert(&mut txn, GROUP_ID, group_id.as_str());
        }
        let changes = txn.insert_set().merge(txn.delete_set()).diff(&earlier);
        drop(txn);
        let mut shapes: HashSet<String> = plan.shape_ids.into_iter().collect();
        shapes.insert(group_id.clone());
        let regrouping = Regrouping { shapes, changes };
        self.settle_regrouped(regrouping, context.origin == EditOrigin::Local)?;
        self.automatic_undo_barrier();
        Ok(ShapeReceipt {
            slide_id: slide_id.to_owned(),
            shape_id: group_id,
            index,
        })
    }

    /// Puts the shapes of a group back on the slide, where the group drew them.
    pub fn ungroup_shapes(
        &self,
        context: &EditCtx,
        slide_id: &str,
        shape_id: &str,
    ) -> EditResult<UngroupReceipt> {
        self.refuse_when_shared()?;
        let placements = {
            let txn = self.doc.transact();
            let slide = slide_snapshot(&txn, &self.package, slide_id)?;
            plan_ungroup(&self.package, &slide, shape_id)?
        };
        self.automatic_undo_barrier();
        self.regrouped.borrow_mut().get_or_insert_default();
        self.raise_version()?;
        let mut txn = self.transact_for(context);
        let order = slide_shape_order(&slide_ref(&txn, slide_id)?, &txn)?;
        let index = clean_shape_order(&order, &mut txn)?
            .iter()
            .position(|id| id == shape_id)
            .ok_or_else(|| EditError::ShapeNotFound(shape_id.to_owned()))?
            as u32;
        order.remove(&mut txn, index);
        let earlier = txn.insert_set().merge(txn.delete_set());
        for placement in &placements {
            shape_ref(&txn, &placement.shape_id)?.insert(&mut txn, GROUP_ID, "");
        }
        let mut changes = txn.insert_set().merge(txn.delete_set()).diff(&earlier);
        let reordered = txn.delete_set().clone();
        shape_ref(&txn, shape_id)?.remove(&mut txn, "id");
        for (offset, placement) in placements.iter().enumerate() {
            order.insert(&mut txn, index + offset as u32, placement.shape_id.as_str());
            let shape = shape_ref(&txn, &placement.shape_id)?;
            for (key, value) in [
                ("x", placement.rect.x as f64),
                ("y", placement.rect.y as f64),
                ("width", placement.rect.width as f64),
                ("height", placement.rect.height as f64),
                ("rotationDeg", placement.rotation_deg),
            ] {
                if crate::deck::map_number(&shape, &txn, key) != Some(value) {
                    shape.insert(&mut txn, key, value);
                }
            }
            for (key, value) in [("flipH", placement.flip_h), ("flipV", placement.flip_v)] {
                if crate::deck::map_bool(&shape, &txn, key).unwrap_or_default() != value {
                    shape.insert(&mut txn, key, value);
                }
            }
        }
        changes.merge_with(txn.delete_set().diff(&reordered));
        drop(txn);
        let shapes = placements
            .iter()
            .map(|placement| placement.shape_id.clone());
        let regrouping = Regrouping {
            shapes: shapes.chain([shape_id.to_owned()]).collect(),
            changes,
        };
        self.settle_regrouped(regrouping, context.origin == EditOrigin::Local)?;
        self.automatic_undo_barrier();
        Ok(UngroupReceipt {
            slide_id: slide_id.to_owned(),
            shape_id: shape_id.to_owned(),
            shape_ids: placements
                .into_iter()
                .map(|placement| placement.shape_id)
                .collect(),
        })
    }
}
