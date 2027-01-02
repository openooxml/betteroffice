use std::collections::{BTreeMap, btree_map};
use std::iter::Enumerate;
use std::slice;

use pdf_writer::{
    Dict, Finish, Name, Null, Pdf, Rect, Ref, Str, TextStr,
    types::{AnnotationFlags, AnnotationType},
};

use crate::hash::DocumentId;
use crate::page::{Document, ElementId, LinkTarget, OutlineItem, Page, Point, Rect as ModelRect};

use super::document::{reserve_ids, too_many_objects};
use super::structure::WrittenTags;
use super::validate::valid_language_tag;
use super::{MemoryBudget, MemoryReservation, PdfError, Warning, WarningKind, canonical_number};

const TREE_FANOUT: usize = 64;

type Destinations<'a> = BTreeMap<&'a str, Destination>;
type DestinationEntries<'a, 'doc> = btree_map::Iter<'a, &'doc str, Destination>;

#[derive(Default)]
pub(super) struct Navigation<'doc> {
    links: Vec<Link<'doc>>,
    destinations: Destinations<'doc>,
    warnings: Vec<Warning>,
}

struct Link<'doc> {
    id: Ref,
    page: u32,
    geometry: LinkGeometry,
    goal: LinkGoal<'doc>,
}

/// Where a link leads and the structure element that holds it.
#[derive(Clone, Copy, PartialEq)]
pub(super) struct LinkGoal<'doc> {
    pub(super) target: &'doc LinkTarget,
    pub(super) element: Option<ElementId>,
}

/// An annotation of a link, its page and the structure element that holds it.
#[derive(Clone, Copy)]
pub(super) struct LinkPlace {
    pub(super) id: Ref,
    pub(super) page: u32,
    pub(super) element: Option<ElementId>,
}

/// How far apart in points two areas of a link may be to count as one.
const MAX_LINK_GAP: f32 = 0.1;

struct LinkRect {
    bounds: [f64; 4],
}

impl LinkRect {
    fn new(rect: ModelRect) -> Option<Self> {
        let [x, y, width, height] = [rect.x, rect.y, rect.width, rect.height].map(f64::from);
        if width == 0.0 || height == 0.0 {
            return None;
        }
        let right = x + width;
        let bottom = y + height;
        Some(Self {
            bounds: [x.min(right), y.min(bottom), x.max(right), y.max(bottom)],
        })
    }

    fn merge(&mut self, other: &Self) -> bool {
        let [left, top, right, bottom] = self.bounds;
        let [other_left, other_top, other_right, other_bottom] = other.bounds;
        if top != other_top || bottom != other_bottom || other_left > right || other_right < left {
            return false;
        }
        self.bounds = [left.min(other_left), top, right.max(other_right), bottom];
        true
    }
}

struct LinkGeometry {
    bounds: [f32; 4],
    quad: Option<[f32; 8]>,
}

impl LinkGeometry {
    /// Takes in the area that goes on where this one ends, in the same line.
    fn join(&mut self, next: &Self) -> bool {
        let [left, bottom, right, top] = self.bounds;
        let [next_left, next_bottom, next_right, next_top] = next.bounds;
        let most = MAX_LINK_GAP.min((top - bottom) * 0.1);
        let is_near = |a: f32, b: f32| (a - b).abs() <= most;
        let gap = left.max(next_left) - right.min(next_right);
        if self.quad.is_some()
            || next.quad.is_some()
            || !is_near(bottom, next_bottom)
            || !is_near(top, next_top)
            || gap > most
        {
            return false;
        }
        self.bounds = [
            left.min(next_left),
            bottom.min(next_bottom),
            right.max(next_right),
            top.max(next_top),
        ];
        true
    }

    fn new(bounds: [f64; 4], matrix: [f64; 6]) -> Result<Option<Self>, PdfError> {
        let [a, b, c, d, _, _] = matrix;
        let [left, top, right, bottom] = bounds;
        let det = a * d - b * c;
        if det == 0.0 {
            return Ok(None);
        }
        let mut points = [[left, bottom], [right, bottom], [right, top], [left, top]];
        if det.is_sign_positive() {
            points.swap(0, 1);
            points.swap(2, 3);
        }
        let [p, q, r, s] = points.map(|point| map_point(matrix, point));
        let [p, q, r, s] = [p?, q?, r?, s?];
        let [px, py] = p;
        let [[pq_x, pq_y], [pr_x, pr_y], [ps_x, ps_y]] =
            [q, r, s].map(|[x, y]| [f64::from(x) - f64::from(px), f64::from(y) - f64::from(py)]);
        let area_twice = (pq_x * pr_y - pq_y * pr_x) + (pr_x * ps_y - pr_y * ps_x);
        if area_twice == 0.0 {
            return Ok(None);
        }
        let [qx, qy] = q;
        let [rx, ry] = r;
        let [sx, sy] = s;
        let bounds = [
            px.min(qx).min(rx).min(sx),
            py.min(qy).min(ry).min(sy),
            px.max(qx).max(rx).max(sx),
            py.max(qy).max(ry).max(sy),
        ];
        let quad = (b != 0.0 || c != 0.0).then_some([px, py, qx, qy, rx, ry, sx, sy]);
        Ok(Some(Self { bounds, quad }))
    }
}

struct Destination {
    page: Ref,
    point: [f32; 2],
}

impl<'doc> Navigation<'doc> {
    pub(super) fn link_count(&self) -> usize {
        self.links.len()
    }

    pub(super) fn places(&self) -> impl ExactSizeIterator<Item = LinkPlace> + '_ {
        self.links.iter().map(|link| LinkPlace {
            id: link.id,
            page: link.page,
            element: link.goal.element,
        })
    }

    pub(super) fn annotations(&self, start: usize) -> impl Iterator<Item = Ref> + '_ {
        self.links.iter().skip(start).map(|link| link.id)
    }

    pub(super) fn links(
        &mut self,
        rects: impl Iterator<Item = &'doc [ModelRect]>,
        goal: LinkGoal<'doc>,
        matrix: [f64; 6],
        next: &mut i32,
        page: u32,
        budget: &MemoryBudget,
    ) -> Result<(), PdfError> {
        if let LinkTarget::Uri(uri) = goal.target
            && !uri.split_once(':').is_some_and(|(scheme, _)| {
                ["http", "https", "mailto"]
                    .iter()
                    .any(|allowed| scheme.eq_ignore_ascii_case(allowed))
            })
        {
            for _ in rects {
                budget.charge(size_of::<Warning>() as u64)?;
                self.warnings.push(Warning {
                    page: Some(page),
                    kind: WarningKind::LinkSchemeRejected,
                });
            }
            return Ok(());
        }
        let [a, b, c, d, _, _] = matrix;
        let axis_aligned = (b == 0.0 && c == 0.0) || (a == 0.0 && d == 0.0);
        let mut current: Option<LinkRect> = None;
        for rect in rects.flatten().copied().filter_map(LinkRect::new) {
            if axis_aligned
                && let Some(open) = current.as_mut()
                && open.merge(&rect)
            {
                continue;
            }
            if let Some(done) = current.replace(rect) {
                self.push_link(done, matrix, goal, next, page, budget)?;
            }
        }
        if let Some(done) = current {
            self.push_link(done, matrix, goal, next, page, budget)?;
        }
        Ok(())
    }

    fn push_link(
        &mut self,
        rect: LinkRect,
        matrix: [f64; 6],
        goal: LinkGoal<'doc>,
        next: &mut i32,
        page: u32,
        budget: &MemoryBudget,
    ) -> Result<(), PdfError> {
        if let Some(geometry) = LinkGeometry::new(rect.bounds, matrix)? {
            // A reader that goes from place to place says the whole link at each of them.
            if goal.element.is_some()
                && let Some(last) = self.links.last_mut()
                && last.page == page
                && last.goal == goal
                && last.geometry.join(&geometry)
            {
                return Ok(());
            }
            let id = Ref::new(reserve_ids(next, 1)?);
            budget.charge(size_of::<Link<'_>>() as u64)?;
            self.links.push(Link {
                id,
                page,
                geometry,
                goal,
            });
        }
        Ok(())
    }

    pub(super) fn destination(
        &mut self,
        name: &'doc str,
        point: Point,
        matrix: [f64; 6],
        page: Ref,
        index: u32,
        budget: &MemoryBudget,
    ) -> Result<(), PdfError> {
        let btree_map::Entry::Vacant(entry) = self.destinations.entry(name) else {
            budget.charge(size_of::<Warning>() as u64)?;
            self.warnings.push(Warning {
                page: Some(index),
                kind: WarningKind::OpUnsupported,
            });
            return Ok(());
        };
        budget.charge(size_of::<(&str, Destination)>() as u64)?;
        let point = map_point(matrix, [f64::from(point.x), f64::from(point.y)])?;
        entry.insert(Destination { page, point });
        Ok(())
    }

    pub(super) fn write(
        mut self,
        writer: &mut NavigationWriter<'_, '_>,
        doc: &Document,
        catalog: Ref,
        tree: Ref,
        tags: Option<&WrittenTags>,
    ) -> Result<Vec<Warning>, PdfError> {
        let link_bytes = self.links.len() * size_of::<Link<'_>>();
        for (index, link) in self.links.into_iter().enumerate() {
            let tag = tags.and_then(|tags| tags.link(index));
            writer.link(link, tag, &self.destinations, &mut self.warnings)?;
        }
        writer.budget.release(link_bytes as u64);

        let outlines = writer.outlines(&doc.outline, &self.destinations, &mut self.warnings)?;
        let dests = if self.destinations.is_empty() {
            None
        } else {
            let node =
                writer.name_node(&mut self.destinations.iter(), self.destinations.len(), true)?;
            Some(node.id)
        };
        let destination_bytes = self.destinations.len() * size_of::<(&str, Destination)>();
        drop(self.destinations);
        writer.budget.release(destination_bytes as u64);
        let labels = writer.labels(&doc.pages)?;
        let lang = doc.lang.as_deref().filter(|lang| valid_language_tag(lang));
        let display_title = doc
            .metadata
            .as_ref()
            .and_then(|metadata| metadata.title.as_deref())
            .is_some_and(|title| !title.is_empty());
        let start = writer.pdf.as_bytes().len();
        let has_navigation = outlines.is_some() || dests.is_some() || labels.is_some();
        if has_navigation || lang.is_some() || display_title || tags.is_some() {
            writer
                .budget
                .check(256 + lang.map_or(0, |lang| lang.len() as u64))?;
        }
        let mut dictionary = writer.pdf.catalog(catalog);
        dictionary.pages(tree);
        if let Some(id) = dests {
            dictionary
                .insert(Name(b"Names"))
                .dict()
                .pair(Name(b"Dests"), id);
        }
        if let Some(id) = outlines {
            dictionary.pair(Name(b"Outlines"), id);
        }
        if let Some(id) = labels {
            dictionary.pair(Name(b"PageLabels"), id);
        }
        if let Some(lang) = lang {
            dictionary.pair(Name(b"Lang"), TextStr(lang));
        }
        if display_title {
            dictionary
                .insert(Name(b"ViewerPreferences"))
                .dict()
                .pair(Name(b"DisplayDocTitle"), true);
        }
        if let Some(tags) = tags {
            dictionary.pair(Name(b"StructTreeRoot"), tags.root);
            dictionary
                .insert(Name(b"MarkInfo"))
                .dict()
                .pair(Name(b"Marked"), true);
        }
        dictionary.finish();
        writer.finish(start)?;
        Ok(self.warnings)
    }
}

pub(super) struct NavigationWriter<'a, 'budget> {
    pub(super) pdf: &'a mut Pdf,
    pub(super) next: &'a mut i32,
    pub(super) budget: &'budget MemoryBudget,
    pub(super) check_output: &'a mut dyn FnMut(usize) -> Result<(), PdfError>,
    pub(super) digest: &'a mut DocumentId,
}

impl<'budget> NavigationWriter<'_, 'budget> {
    pub(super) fn finish(&mut self, start: usize) -> Result<(), PdfError> {
        let bytes = self.pdf.as_bytes();
        (self.check_output)(bytes.len())?;
        if let Some(added) = bytes.get(start..) {
            self.digest.update(added);
        }
        Ok(())
    }

    fn link(
        &mut self,
        link: Link<'_>,
        tag: Option<(i32, &str)>,
        dests: &Destinations<'_>,
        warnings: &mut Vec<Warning>,
    ) -> Result<(), PdfError> {
        let action = match link.goal.target {
            LinkTarget::Uri(uri) => Some((Name(b"URI"), Name(b"URI"), uri)),
            LinkTarget::Dest(name) if dests.contains_key(name.as_str()) => {
                Some((Name(b"GoTo"), Name(b"D"), name))
            }
            LinkTarget::Dest(name) => {
                missing_destination(name, Some(link.page), self.budget, warnings)?;
                None
            }
        };
        let action_bytes = action.map_or(0, |(_, _, value)| string_cost(value) + 96);
        let geometry_bytes = if link.geometry.quad.is_some() {
            704
        } else {
            288
        };
        let tag_bytes = tag.map_or(0, |(_, text)| string_cost(text) + 32);
        self.budget
            .check(geometry_bytes + action_bytes + tag_bytes)?;
        let start = self.pdf.as_bytes().len();
        let [left, bottom, right, top] = link.geometry.bounds;
        let mut annotation = self.pdf.annotation(link.id);
        annotation
            .subtype(AnnotationType::Link)
            .rect(Rect::new(left, bottom, right, top))
            .flags(AnnotationFlags::PRINT);
        annotation.insert(Name(b"Border")).array().items([0, 0, 0]);
        if let Some(quad) = link.geometry.quad {
            annotation.insert(Name(b"QuadPoints")).array().items(quad);
        }
        if let Some((key, text)) = tag {
            annotation.struct_parent(key);
            annotation.contents(TextStr(text));
        }
        if let Some((kind, key, value)) = action {
            let mut action = annotation.insert(Name(b"A")).dict();
            action.pair(Name(b"S"), kind);
            action.pair(key, Str(value.as_bytes()));
        }
        annotation.finish();
        self.finish(start)
    }

    fn name_node<'doc>(
        &mut self,
        entries: &mut DestinationEntries<'_, 'doc>,
        count: usize,
        root: bool,
    ) -> Result<NameNode<'doc>, PdfError> {
        let id = Ref::new(reserve_ids(self.next, 1)?);
        if count <= TREE_FANOUT {
            let start = self.pdf.as_bytes().len();
            let mut estimated = 128;
            self.budget.check(estimated)?;
            let mut node = self.pdf.indirect(id).dict();
            let mut names = node.insert(Name(b"Names")).array();
            let mut first = None;
            let mut last = None;
            for (&name, dest) in entries.take(count) {
                estimated += 192 + string_cost(name);
                self.budget.check(estimated)?;
                first.get_or_insert(name);
                last = Some(name);
                names.item(Str(name.as_bytes()));
                let [left, top] = dest.point;
                let mut xyz = names.push().array();
                xyz.item(dest.page).item(Name(b"XYZ")).item(left).item(top);
                xyz.push().primitive(Null);
            }
            names.finish();
            let [first, last] = name_limits(first, last)?;
            if !root {
                self.budget
                    .check(estimated + string_cost(first) + string_cost(last))?;
                write_name_limits(&mut node, first, last);
            }
            node.finish();
            self.finish(start)?;
            return Ok(NameNode { id, first, last });
        }

        let mut child_capacity = TREE_FANOUT;
        while count.div_ceil(child_capacity) > TREE_FANOUT {
            child_capacity = child_capacity.saturating_mul(TREE_FANOUT);
        }
        let children = count.div_ceil(child_capacity);
        let _storage = self.budget.reserve((children * size_of::<Ref>()) as u64)?;
        let mut kids = Vec::with_capacity(children);
        let mut first = None;
        let mut last = None;
        for index in 0..children {
            let size = child_capacity.min(count - index * child_capacity);
            let child = self.name_node(entries, size, false)?;
            kids.push(child.id);
            first.get_or_insert(child.first);
            last = Some(child.last);
        }
        let [first, last] = name_limits(first, last)?;
        self.budget
            .check(128 + children as u64 * 24 + string_cost(first) + string_cost(last))?;
        let start = self.pdf.as_bytes().len();
        let mut node = self.pdf.indirect(id).dict();
        node.insert(Name(b"Kids")).array().items(kids);
        if !root {
            write_name_limits(&mut node, first, last);
        }
        node.finish();
        self.finish(start)?;
        Ok(NameNode { id, first, last })
    }

    fn labels(&mut self, pages: &[Page]) -> Result<Option<Ref>, PdfError> {
        if !pages.iter().any(|page| page.label.is_some()) {
            return Ok(None);
        }
        let id = Ref::new(reserve_ids(self.next, 1)?);
        let start = self.pdf.as_bytes().len();
        let mut estimated = 128;
        self.budget.check(estimated)?;
        let mut node = self.pdf.indirect(id).dict();
        let mut entries = node.insert(Name(b"Nums")).array();
        let mut previous = None;
        for (index, page) in pages.iter().enumerate() {
            let label = page.label.as_deref();
            if index != 0 && label == previous {
                continue;
            }
            previous = label;
            estimated += 96 + label.map_or(0, string_cost);
            self.budget.check(estimated)?;
            let index = i32::try_from(index).map_err(|_| too_many_objects())?;
            entries.item(index);
            let mut entry = entries.push().dict();
            if let Some(label) = label {
                entry.pair(Name(b"P"), TextStr(label));
            } else {
                let start = index.checked_add(1).ok_or_else(too_many_objects)?;
                entry.pair(Name(b"S"), Name(b"D"));
                entry.pair(Name(b"St"), start);
            }
        }
        entries.finish();
        node.finish();
        self.finish(start)?;
        Ok(Some(id))
    }

    fn outlines(
        &mut self,
        items: &[OutlineItem],
        destinations: &Destinations<'_>,
        warnings: &mut Vec<Warning>,
    ) -> Result<Option<Ref>, PdfError> {
        if items.is_empty() {
            return Ok(None);
        }
        let root = Ref::new(reserve_ids(self.next, 1)?);
        let mut levels = vec![self.outline_level(items, root, None)?];
        while let Some(level) = levels.last_mut() {
            if let Some((offset, item)) = level.items.next() {
                let id = level.first + offset as i32;
                let node = OutlineNode {
                    item,
                    id: Ref::new(id),
                    parent: level.parent,
                    prev: (id > level.first).then(|| Ref::new(id - 1)),
                    next: (id < level.last).then(|| Ref::new(id + 1)),
                };
                if item.children.is_empty() {
                    self.outline_item(node, None, destinations, warnings)?;
                } else {
                    levels.push(self.outline_level(&item.children, node.id, Some(node))?);
                }
            } else if let Some(level) = levels.pop() {
                let children = OutlineChildren {
                    first: Ref::new(level.first),
                    last: Ref::new(level.last),
                    count: *self.next - level.first,
                };
                if let Some(owner) = level.owner {
                    self.outline_item(owner, Some(children), destinations, warnings)?;
                } else {
                    self.budget.check(128)?;
                    let start = self.pdf.as_bytes().len();
                    let mut dictionary = self.pdf.indirect(root).dict();
                    dictionary.pair(Name(b"Type"), Name(b"Outlines"));
                    children.write(&mut dictionary);
                    dictionary.finish();
                    self.finish(start)?;
                }
            }
        }
        Ok(Some(root))
    }

    fn outline_level<'doc>(
        &mut self,
        items: &'doc [OutlineItem],
        parent: Ref,
        owner: Option<OutlineNode<'doc>>,
    ) -> Result<OutlineLevel<'doc, 'budget>, PdfError> {
        let storage = self
            .budget
            .reserve(size_of::<OutlineLevel<'_, '_>>() as u64)?;
        let first = reserve_ids(self.next, items.len())?;
        Ok(OutlineLevel {
            items: items.iter().enumerate(),
            parent,
            owner,
            first,
            last: *self.next - 1,
            _storage: storage,
        })
    }

    fn outline_item(
        &mut self,
        node: OutlineNode<'_>,
        children: Option<OutlineChildren>,
        destinations: &Destinations<'_>,
        warnings: &mut Vec<Warning>,
    ) -> Result<(), PdfError> {
        let has_dest = destinations.contains_key(node.item.dest.as_str());
        if !has_dest {
            missing_destination(&node.item.dest, None, self.budget, warnings)?;
        }
        self.budget
            .check(256 + string_cost(&node.item.title) + string_cost(&node.item.dest))?;
        let start = self.pdf.as_bytes().len();
        let mut item = self.pdf.indirect(node.id).dict();
        item.pair(Name(b"Title"), TextStr(&node.item.title));
        item.pair(Name(b"Parent"), node.parent);
        if let Some(id) = node.prev {
            item.pair(Name(b"Prev"), id);
        }
        if let Some(id) = node.next {
            item.pair(Name(b"Next"), id);
        }
        if let Some(children) = children {
            children.write(&mut item);
        }
        if has_dest {
            item.pair(Name(b"Dest"), Str(node.item.dest.as_bytes()));
        }
        item.finish();
        self.finish(start)
    }
}

struct NameNode<'a> {
    id: Ref,
    first: &'a str,
    last: &'a str,
}

fn name_limits<'a>(
    first: Option<&'a str>,
    last: Option<&'a str>,
) -> Result<[&'a str; 2], PdfError> {
    first
        .zip(last)
        .map(|(first, last)| [first, last])
        .ok_or_else(|| PdfError::InvalidDocument("empty destination name tree node".into()))
}

fn write_name_limits(node: &mut Dict<'_>, first: &str, last: &str) {
    node.insert(Name(b"Limits"))
        .array()
        .items([Str(first.as_bytes()), Str(last.as_bytes())]);
}

struct OutlineLevel<'doc, 'budget> {
    items: Enumerate<slice::Iter<'doc, OutlineItem>>,
    parent: Ref,
    owner: Option<OutlineNode<'doc>>,
    first: i32,
    last: i32,
    _storage: MemoryReservation<'budget>,
}

struct OutlineNode<'doc> {
    item: &'doc OutlineItem,
    id: Ref,
    parent: Ref,
    prev: Option<Ref>,
    next: Option<Ref>,
}

struct OutlineChildren {
    first: Ref,
    last: Ref,
    count: i32,
}

impl OutlineChildren {
    fn write(self, dictionary: &mut Dict<'_>) {
        dictionary.pair(Name(b"First"), self.first);
        dictionary.pair(Name(b"Last"), self.last);
        dictionary.pair(Name(b"Count"), self.count);
    }
}

fn missing_destination(
    name: &str,
    page: Option<u32>,
    budget: &MemoryBudget,
    warnings: &mut Vec<Warning>,
) -> Result<(), PdfError> {
    budget.charge(size_of::<Warning>() as u64 + name.len() as u64)?;
    warnings.push(Warning {
        page,
        kind: WarningKind::DestinationMissing { name: name.into() },
    });
    Ok(())
}

fn string_cost(value: &str) -> u64 {
    value.len() as u64 * 4
}

fn map_point([a, b, c, d, e, f]: [f64; 6], [x, y]: [f64; 2]) -> Result<[f32; 2], PdfError> {
    let point = [(a * x + c * y + e) as f32, (b * x + d * y + f) as f32].map(canonical_number);
    if point.into_iter().all(f32::is_finite) {
        Ok(point)
    } else {
        Err(PdfError::InvalidDocument(
            "navigation coordinates exceed the representable range".into(),
        ))
    }
}
