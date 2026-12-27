use std::collections::hash_map::Entry;
use std::collections::{BTreeMap, HashMap};
use std::mem::{Discriminant, discriminant};
use std::ops::Range;
use std::rc::Rc;

use betteroffice_docx::{Document, Error, RenderLayout, RenderedPage, TextRange};
use docx_edit::bridge::{BridgeError, LoweringMap, RenderEnv, yrs_doc_to_mapped_layout_blocks};
use docx_edit::structured::{
    Anchor as FragmentAnchor, DocxLayoutMap, FragmentSlice, OccurrenceRegion, PageExportOptions,
    PageFragment, RevisionView, StoryOccurrence, StorySelection,
};
use docx_edit::{EditTextView, SegmentContent, StorySegment};
use docx_layout::display_list::{DisplayList, DisplayPage, DocAttrs, Primitive};
use docx_layout::footnotes::SectionNoteNumbering;
use docx_layout::hit::{RangeRectIndex, caret_rect, note_primitives};
use docx_layout::regions::RegionLayoutInput;
use serde::Serialize;
use serde_json::json;

use super::{Anchor, DocxAgentDocument, names};
use crate::crop::CropPlan;
use crate::render::{image_warnings, union};
use crate::{DocumentToolError, PageRect, Rect, RenderAround, RenderedArea, Result};

pub(super) struct Found {
    pub hits: Vec<(PageRect, (f64, f64))>,
    pub display: Rc<DisplayList>,
    pub page_count: u32,
}

impl DocxAgentDocument {
    /// Returns the anchor's rectangles in page order.
    pub fn locate(&self, anchor: &Anchor) -> Result<Vec<PageRect>> {
        self.document.with_render_layout(
            |layout| find(&self.document, layout, anchor),
            |found, _| Ok(found.hits.into_iter().map(|(hit, _)| hit).collect()),
        )
    }

    /// Renders one crop per page occupied by the anchor.
    pub fn render_around(&self, request: &RenderAround<Anchor>) -> Result<Vec<RenderedArea>> {
        if !request.scale.is_finite() || request.scale <= 0.0 {
            return Err(DocumentToolError::new(
                "INVALID_SCALE",
                "scale must be finite and positive",
            ));
        }
        self.document.with_render_layout(
            |layout| find(&self.document, layout, &request.anchor),
            |found, paint| {
                let mut areas = Vec::with_capacity(found.hits.len());
                for (hit, size) in found.hits {
                    let page = hit.page as usize - 1;
                    let surface = surface(&found.display, page)?;
                    let plan = page_plan(request, &hit, size, surface)?;
                    let rendered = paint(&found.display, page, plan.scale)?;
                    areas.push(RenderedArea::from_page(
                        &rendered.bytes,
                        hit,
                        found.page_count,
                        plan,
                        warnings(&rendered),
                    )?);
                }
                Ok(areas)
            },
        )
    }
}

/// The one-based `page` of a display list.
pub(super) fn page_surface(display: &DisplayList, page: u32) -> Result<&DisplayPage> {
    let count = display.pages.len();
    match page.checked_sub(1) {
        Some(index) if (index as usize) < count => surface(display, index as usize),
        _ => Err(DocumentToolError {
            details: Some(json!({ "pageCount": count })),
            ..DocumentToolError::new(
                "PAGE_OUT_OF_RANGE",
                format!("Choose a page from 1 to {count}."),
            )
        }),
    }
}

pub(super) fn surface(display: &DisplayList, page: usize) -> Result<&DisplayPage> {
    let surface = display.pages.get(page);
    surface.ok_or_else(|| DocumentToolError::engine("page could not be built"))
}

pub(super) fn page_plan(
    request: &RenderAround<Anchor>,
    hit: &PageRect,
    size: (f64, f64),
    surface: &DisplayPage,
) -> Result<CropPlan> {
    let width = surface.width.as_f64().unwrap_or_default();
    let height = surface.height.as_f64().unwrap_or_default();
    request.plan(hit, None, size, |scale| {
        let extent = |size: f64| {
            if scale == 1.0 {
                (size as f32).ceil() as u32
            } else {
                (size * f64::from(scale)).ceil() as u32
            }
        };
        (extent(width), extent(height))
    })
}

pub(super) fn warnings(page: &RenderedPage) -> Vec<String> {
    let pictures = page.skipped_pictures.len();
    let mut warnings = image_warnings(page.skipped_images.saturating_sub(pictures));
    match pictures {
        0 => {}
        1 => warnings.push(
            "1 picture could not be drawn; the preview shows a placeholder in its place.".into(),
        ),
        n => warnings.push(format!(
            "{n} pictures could not be drawn; the preview shows a placeholder in their place."
        )),
    }
    for (name, count) in &page.skipped_effects {
        if *count > 0 {
            warnings.push(format!("Skipped effect {name} ({count})."));
        }
    }
    if !page.substitutions.is_empty() {
        warnings.push("Preview uses BetterOffice layout and bundled substitute fonts.".into());
    }
    warnings
}

/// Where `layout`, which is one of `document`, shows an anchor of `document`.
pub(super) fn find(
    document: &Document,
    layout: &RenderLayout<'_>,
    anchor: &Anchor,
) -> Result<Option<Found>> {
    let anchor = &names::in_layout(document, layout, anchor)?;
    let engine = layout.engine;
    let options = PageExportOptions {
        stories: Some(vec![
            StorySelection::Body,
            StorySelection::Headers,
            StorySelection::Footers,
            StorySelection::Footnotes,
            StorySelection::Endnotes,
        ]),
        include_geometry: Some(!matches!(anchor, Anchor::Range(_))),
        ..PageExportOptions::new(RevisionView::Markup)
    };
    let export = engine
        .export_structured_with_pages(&options)
        .map_err(|refusal| Error::Export(refusal.failure))?
        .content;
    if export.structured.truncated || export.layout.truncated {
        return Err(DocumentToolError::new(
            "LIMIT_EXCEEDED",
            "document exceeds the structured export limits for locating anchors",
        ));
    }
    let map = export.layout;
    let selection = match anchor {
        Anchor::Range(range) => Some(selected_units(engine.doc(), range)?),
        _ => None,
    };
    let mut pages = BTreeMap::<_, Vec<_>>::new();
    let selected = select(&map, anchor, selection.as_ref());
    if let (Err(_), Anchor::Paragraph(target)) = (&selected, anchor) {
        engine
            .doc()
            .story_segments(&target.story)
            .map_err(Error::from)?;
    }
    for fragment in selected? {
        pages.entry(fragment.page_index).or_default().push(fragment);
    }
    let occurrences: HashMap<_, _> = map
        .occurrences
        .iter()
        .map(|occurrence| (occurrence.id.as_str(), occurrence))
        .collect();
    let mut geometry = RangeGeometry {
        engine,
        request: layout.request,
        positions: HashMap::new(),
    };
    let Some(display) = layout.display(&|page| pages.contains_key(&(page as u32))) else {
        return Ok(None);
    };
    let mut hits = Vec::new();
    for (page_index, fragments) in pages {
        let page = page_index as usize;
        let display_page = surface(&display, page)?;
        let mut indexes = HashMap::new();
        let mut blocks = HashMap::new();
        for fragment in fragments {
            let key = (&fragment.occurrence_id, &fragment.block_id);
            let (rects, fallback) = match blocks.entry(key) {
                Entry::Occupied(block) => block.into_mut(),
                Entry::Vacant(block) => {
                    let (story, para_id) = paragraph_of(fragment).expect("selected paragraph");
                    let occurrence = occurrences
                        .get(fragment.occurrence_id.as_str())
                        .ok_or_else(|| {
                            DocumentToolError::engine("fragment names an unknown occurrence")
                        })?;
                    block.insert((
                        geometry.rects(
                            &mut indexes,
                            occurrence,
                            display_page,
                            story,
                            para_id,
                            selection.as_ref(),
                        )?,
                        Vec::new(),
                    ))
                }
            };
            if rects.is_empty()
                && selection.is_none()
                && let Some(geometry) = &fragment.geometry
            {
                fallback.extend(geometry.rects.iter().map(|rect| Rect {
                    x: rect.x,
                    y: rect.y,
                    width: rect.width,
                    height: rect.height,
                }));
            }
        }
        let mut rects: Vec<_> = blocks
            .into_values()
            .flat_map(|(rects, fallback)| if rects.is_empty() { fallback } else { rects })
            .collect();
        if rects.is_empty() {
            continue;
        }
        rects.sort_by(rect_order);
        let size = map
            .pages
            .get(page)
            .filter(|record| record.page_index == page_index)
            .ok_or_else(|| DocumentToolError::engine("fragment names an unknown page"))?
            .size;
        hits.push((
            PageRect {
                page: page_index + 1,
                bounds: union(&rects),
                rects,
            },
            (size.width, size.height),
        ));
    }
    if hits.is_empty() {
        return Err(DocumentToolError::new(
            "UNKNOWN_REF",
            "anchor has no placed content",
        ));
    }
    Ok(Some(Found {
        hits,
        display,
        page_count: map.pages.len() as u32,
    }))
}

fn rect_order(left: &Rect, right: &Rect) -> std::cmp::Ordering {
    left.y.total_cmp(&right.y).then(left.x.total_cmp(&right.x))
}

/// The place in the document of a primitive that shows text or an object.
pub(super) fn attrs(primitive: &Primitive) -> Option<&DocAttrs> {
    match primitive {
        Primitive::Text(run) => Some(&run.attrs),
        Primitive::GlyphRun(run) if !run.glyphs.is_empty() => Some(&run.attrs),
        Primitive::Image(image) => Some(&image.attrs),
        Primitive::Shape(shape) if shape.attrs.inline_shape_atom == Some(true) => {
            Some(&shape.attrs)
        }
        _ => None,
    }
}

pub(super) struct LineRangeIndex<'a> {
    lines: Vec<(i64, i64, RangeRectIndex<'a>)>,
    widest: i64,
}

impl<'a> LineRangeIndex<'a> {
    pub fn new(primitives: &'a [Primitive], page: usize) -> Self {
        let mut hits = primitives
            .iter()
            .enumerate()
            .filter_map(|(index, primitive)| {
                let attrs = attrs(primitive)?;
                let start = attrs.doc_start?;
                Some((
                    index,
                    attrs,
                    start,
                    attrs.doc_end?.max(start.saturating_add(1)),
                ))
            })
            .peekable();
        let mut lines = Vec::new();
        let mut widest = 0;
        while let Some((first, attrs, mut start, mut end)) = hits.next() {
            let mut last = first;
            while let Some((index, _, next_start, next_end)) =
                hits.next_if(|(_, next, ..)| same_line(attrs, next))
            {
                last = index;
                start = start.min(next_start);
                end = end.max(next_end);
            }
            let index = RangeRectIndex::new(&primitives[first..=last], page);
            lines.push((start, end, index));
            widest = widest.max(end.saturating_sub(start));
        }
        lines.sort_by_key(|(start, ..)| *start);
        Self { lines, widest }
    }

    pub fn rects(&self, ranges: &[(i64, i64)]) -> Vec<Rect> {
        let mut lines: HashMap<usize, Rect> = HashMap::new();
        for &(from, to) in ranges {
            let first = self
                .lines
                .partition_point(|(start, ..)| *start < from.saturating_sub(self.widest));
            for (offset, (_, end, index)) in self.lines[first..]
                .iter()
                .take_while(|(start, ..)| *start < to)
                .enumerate()
            {
                if *end <= from {
                    continue;
                }
                for rect in index.rects(from, to) {
                    let rect = Rect {
                        x: rect.x,
                        y: rect.y,
                        width: rect.width,
                        height: rect.height,
                    };
                    lines
                        .entry(first + offset)
                        .and_modify(|line| *line = union(&[*line, rect]))
                        .or_insert(rect);
                }
            }
        }
        lines.into_values().collect()
    }
}

fn same_line(left: &DocAttrs, right: &DocAttrs) -> bool {
    left.line_index.is_some()
        && left.line_index == right.line_index
        && (left.block_id.is_some() || left.block_key.is_some() || left.para_id.is_some())
        && left.block_id == right.block_id
        && left.block_key == right.block_key
        && left.para_id == right.para_id
        && left.fragment_doc_start == right.fragment_doc_start
        && left.fragment_doc_end == right.fragment_doc_end
        && left.table == right.table
        && left.cell == right.cell
}

#[derive(Clone, Copy)]
enum CaretEdge {
    Leading,
    Trailing,
}

pub(super) struct StoryUnits {
    by_paragraph: HashMap<String, Vec<Range<u32>>>,
    caret: Option<CaretEdge>,
}

type DisplayPositions = HashMap<String, Vec<(i64, i64)>>;
type PageRangeIndexes<'a> = HashMap<(Discriminant<OccurrenceRegion>, &'a str), LineRangeIndex<'a>>;

/// Where each display position of a story comes from.
pub(super) fn lower(
    engine: &docx_edit::EngineSession,
    request: &str,
    story: &str,
) -> Result<LoweringMap> {
    let request: RegionLayoutInput =
        serde_json::from_str(request).map_err(DocumentToolError::engine)?;
    let (_, regions, _, _, env, _) = request.split();
    let mut env: RenderEnv = serde_json::from_value(env).map_err(DocumentToolError::engine)?;
    if regions.sections.len() <= 1 {
        let line = regions.paragraph_spacing_line_px(0);
        env.paragraph_spacing_line_px = (line != 16.0).then_some(line);
        env.doc_grid_pitch_px = regions.doc_grid_snap_pitch_px(0);
    }
    env.note_numbering = SectionNoteNumbering::for_regions(&regions);
    let (_, map) =
        yrs_doc_to_mapped_layout_blocks(engine.doc(), story, &env).map_err(
            |error| match error {
                BridgeError::Edit(error) => DocumentToolError::from(Error::Edit(error)),
                error => DocumentToolError::engine(error),
            },
        )?;
    Ok(map)
}

struct RangeGeometry<'a> {
    engine: &'a docx_edit::EngineSession,
    request: &'a str,
    positions: HashMap<String, DisplayPositions>,
}

impl RangeGeometry<'_> {
    fn rects<'a>(
        &mut self,
        indexes: &mut PageRangeIndexes<'a>,
        occurrence: &'a StoryOccurrence,
        page: &'a DisplayPage,
        story: &str,
        para_id: &str,
        selection: Option<&StoryUnits>,
    ) -> Result<Vec<Rect>> {
        let positions = match self.positions.entry(occurrence.story.clone()) {
            Entry::Occupied(entry) => entry.into_mut(),
            Entry::Vacant(entry) => {
                let map = lower(self.engine, self.request, &occurrence.story)?;
                let mut positions = DisplayPositions::new();
                for span in map.spans {
                    let (slot, id) = &map.paragraphs[span.paragraph as usize];
                    if map.stories[*slot as usize] != story {
                        continue;
                    }
                    let whole = span.raw_start..span.raw_end;
                    let ranges = match selection {
                        Some(selection) => match selection.by_paragraph.get(id) {
                            Some(ranges) => ranges.as_slice(),
                            None => continue,
                        },
                        None if id == para_id => std::slice::from_ref(&whole),
                        None => continue,
                    };
                    let first = ranges.partition_point(|range| range.end <= span.raw_start);
                    for range in ranges[first..]
                        .iter()
                        .take_while(|range| range.start < span.raw_end)
                    {
                        let (start, end) = if span.atom {
                            (span.pm_start, span.pm_end)
                        } else {
                            let start = range.start.max(span.raw_start) - span.raw_start;
                            let end = range.end.min(span.raw_end) - span.raw_start;
                            (
                                span.pm_start + u64::from(start),
                                span.pm_start + u64::from(end),
                            )
                        };
                        let ranges = positions.entry(id.clone()).or_default();
                        if let Some((_, previous_end)) = ranges.last_mut()
                            && *previous_end == start as i64
                        {
                            *previous_end = end as i64;
                        } else {
                            ranges.push((start as i64, end as i64));
                        }
                    }
                }
                if let Some(selection) = selection.filter(|selection| selection.caret.is_some()) {
                    for (start, paragraph) in map.paragraph_blocks {
                        let (slot, id) = &map.paragraphs[paragraph as usize];
                        if map.stories[*slot as usize] == story
                            && selection.by_paragraph.get(id).is_some_and(Vec::is_empty)
                        {
                            let pos = start as i64 + 1;
                            positions.entry(id.clone()).or_default().push((pos, pos));
                        }
                    }
                }
                entry.insert(positions)
            }
        };
        let Some(positions) = positions.get(para_id) else {
            return Ok(Vec::new());
        };
        if let Some(edge) = selection.and_then(|selection| selection.caret) {
            let primitives = region_primitives(occurrence, page).ok_or_else(missing_region)?;
            let &(start, end) = match edge {
                CaretEdge::Leading => positions.first(),
                CaretEdge::Trailing => positions.last(),
            }
            .expect("a caret has a display position");
            return Ok(caret_on_page(page, primitives, start, end, edge)
                .into_iter()
                .collect());
        }
        let index = page_range_index(indexes, occurrence, page)?;
        Ok(index.rects(positions))
    }
}

fn page_range_index<'page, 'index>(
    indexes: &'index mut PageRangeIndexes<'page>,
    occurrence: &'page StoryOccurrence,
    page: &'page DisplayPage,
) -> Result<&'index LineRangeIndex<'page>> {
    let key = (discriminant(&occurrence.region), occurrence.story.as_str());
    let index = match indexes.entry(key) {
        Entry::Occupied(entry) => entry.into_mut(),
        Entry::Vacant(entry) => {
            let primitives = region_primitives(occurrence, page).ok_or_else(missing_region)?;
            entry.insert(LineRangeIndex::new(
                primitives,
                occurrence.page_index as usize,
            ))
        }
    };
    Ok(index)
}

fn missing_region() -> DocumentToolError {
    DocumentToolError::engine("anchor's page region could not be built")
}

fn region_primitives<'a>(
    occurrence: &StoryOccurrence,
    page: &'a DisplayPage,
) -> Option<&'a [Primitive]> {
    match &occurrence.region {
        OccurrenceRegion::Body => Some(&page.primitives),
        OccurrenceRegion::Header { .. } => Some(&page.header.as_ref()?.primitives),
        OccurrenceRegion::Footer { .. } => Some(&page.footer.as_ref()?.primitives),
        OccurrenceRegion::Footnote { note_id, .. } | OccurrenceRegion::Endnote { note_id, .. } => {
            let id: i64 = note_id.parse().ok()?;
            let endnote = matches!(occurrence.region, OccurrenceRegion::Endnote { .. });
            page.note_areas
                .iter()
                .filter(|area| (area.kind.as_deref() == Some("endnote")) == endnote)
                .flat_map(note_primitives)
                .find_map(|(note, primitives)| (note == id).then_some(primitives))
        }
    }
}

fn caret_on_page(
    page: &DisplayPage,
    primitives: &[Primitive],
    start: i64,
    end: i64,
    edge: CaretEdge,
) -> Option<Rect> {
    let trailing = matches!(edge, CaretEdge::Trailing);
    let pos = if trailing { end } else { start };
    let covers = |attrs: &DocAttrs| {
        attrs.doc_start.zip(attrs.doc_end).is_some_and(|(lo, hi)| {
            if trailing {
                lo < pos && pos <= hi
            } else {
                (lo <= pos && pos < hi) || (lo == pos && hi == pos)
            }
        })
    };
    if let Some(primitive) = primitives.iter().find(|primitive| match primitive {
        Primitive::Text(run) => covers(&run.attrs),
        Primitive::GlyphRun(run) => !run.glyphs.is_empty() && covers(&run.attrs),
        _ => false,
    }) {
        let display = DisplayList {
            contract_version: None,
            pages: vec![DisplayPage {
                primitives: vec![primitive.clone()],
                ..page.clone()
            }],
        };
        let caret = caret_rect(&display, pos)?;
        return Some(Rect {
            x: caret.x,
            y: caret.y,
            width: 0.0,
            height: caret.height,
        });
    }
    primitives.iter().find_map(|primitive| {
        let (attrs, x, y, width, height) = match primitive {
            Primitive::Image(image) => (&image.attrs, &image.x, &image.y, &image.w, &image.h),
            Primitive::Shape(shape) if shape.attrs.inline_shape_atom == Some(true) => {
                (&shape.attrs, &shape.x, &shape.y, &shape.w, &shape.h)
            }
            _ => return None,
        };
        let rtl = attrs.bidi_level.is_some_and(|level| level % 2 == 1);
        covers(attrs).then(|| Rect {
            x: x.as_f64().unwrap_or_default()
                + if trailing != rtl {
                    width.as_f64().unwrap_or_default()
                } else {
                    0.0
                },
            y: y.as_f64().unwrap_or_default(),
            width: 0.0,
            height: height.as_f64().unwrap_or_default(),
        })
    })
}

fn paragraph_of(fragment: &PageFragment) -> Option<(&str, &str)> {
    match &fragment.anchor {
        FragmentAnchor::Paragraph { story, para_id } => Some((story, para_id)),
        FragmentAnchor::Range(range) => Some((&range.story, &range.start.para_id)),
        _ => None,
    }
}

pub(super) fn active(value: impl Serialize) -> bool {
    serde_json::to_value(value).is_ok_and(|value| !value.is_null())
}

/// The length of a segment, and whether it can stand before the text of a paragraph.
pub(super) fn extent(segment: &StorySegment) -> (u32, bool) {
    match &segment.content {
        SegmentContent::Text(text) => (text.encode_utf16().count() as u32, false),
        SegmentContent::OtherEmbed { kind, .. } => (
            1,
            matches!(
                kind.as_str(),
                "table" | "blockSdt" | "pageBreak" | "columnBreak"
            ),
        ),
        SegmentContent::Pilcrow(_) => (1, false),
    }
}

/// What `view` shows of a paragraph whose contents start at the story unit `raw`: each segment
/// with its text offsets and its first unit.
pub(super) fn shown(
    contents: &[StorySegment],
    view: EditTextView,
    mut raw: u32,
) -> Vec<(Range<u32>, u32, &StorySegment)> {
    let hidden = match view {
        EditTextView::Accepted => "del",
        EditTextView::Original => "ins",
    };
    let mut visible = Vec::new();
    let mut projected = 0;
    let mut leading = true;
    for segment in contents {
        let (len, block) = extent(segment);
        if !leading || !block {
            leading = false;
            if !segment.attributes.get(hidden).is_some_and(active) {
                visible.push((projected..projected + len, raw, segment));
                projected += len;
            }
        }
        raw += len;
    }
    visible
}

/// The text of a paragraph as ranges count it. An object is one U+FFFC.
pub(super) fn shown_text(shown: &[(Range<u32>, u32, &StorySegment)]) -> String {
    let mut text = String::new();
    for (_, _, segment) in shown {
        match &segment.content {
            SegmentContent::Text(part) => text.push_str(part),
            _ => text.push('\u{FFFC}'),
        }
    }
    text
}

fn selected_units(doc: &docx_edit::EditingDoc, range: &TextRange) -> Result<StoryUnits> {
    let units = doc.story_segment_units(&range.story);
    selected_in(&units.map_err(Error::from)?, range)
}

pub(super) fn selected_in(units: &[Vec<StorySegment>], range: &TextRange) -> Result<StoryUnits> {
    let physical: Vec<_> = units
        .iter()
        .filter_map(|unit| {
            let (last, contents) = unit.split_last()?;
            let SegmentContent::Pilcrow(mark) = &last.content else {
                return None;
            };
            let revised = ["ins", "del"]
                .iter()
                .any(|key| last.attributes.get(*key).is_some_and(active))
                || ["pPrIns", "pPrDel"]
                    .iter()
                    .any(|key| mark.values.get(*key).is_some_and(active));
            Some((contents, mark.para_id.as_str(), revised))
        })
        .collect();
    let position = |id: &str| {
        physical
            .iter()
            .position(|&(_, para_id, _)| para_id == id)
            .ok_or_else(|| Error::ParagraphNotFound(id.to_owned()))
    };
    let first = position(&range.start.para_id)?;
    let last = position(&range.end.para_id)?;
    if (first, range.start.offset) > (last, range.end.offset) {
        return Err(DocumentToolError::new(
            "INVALID_RANGE",
            "range end precedes its start",
        ));
    }
    if physical[first.saturating_sub(1)..=last]
        .iter()
        .any(|&(_, _, revised)| revised)
    {
        return Err(DocumentToolError::new(
            "UNSUPPORTED",
            "range touches a paragraph affected by a tracked paragraph-mark revision",
        ));
    }
    let mut selected = StoryUnits {
        by_paragraph: HashMap::new(),
        caret: None,
    };
    let mut raw = 0;
    for (at, &(unit, para_id, _)) in physical.iter().enumerate().take(last + 1) {
        let start = raw;
        raw += unit.iter().map(|segment| extent(segment).0).sum::<u32>() + 1;
        if at < first {
            continue;
        }
        let visible = shown(unit, range.view, start);
        let projected = visible.last().map_or(0, |(span, ..)| span.end);
        let mut from = if at == first { range.start.offset } else { 0 };
        let mut to = if at == last {
            range.end.offset
        } else {
            projected
        };
        if from > projected || to > projected {
            return Err(DocumentToolError::new(
                "INVALID_RANGE",
                "range offset exceeds paragraph length",
            ));
        }
        if range.start == range.end {
            selected.caret = Some(if from == projected && projected > 0 {
                CaretEdge::Trailing
            } else {
                CaretEdge::Leading
            });
            if projected == 0 {
                selected.by_paragraph.insert(para_id.to_owned(), Vec::new());
                break;
            }
            from = from.min(projected - 1);
            to = from + 1;
        }
        for (span, raw, _) in visible {
            let start = span.start.max(from);
            let end = span.end.min(to);
            if start < end {
                selected
                    .by_paragraph
                    .entry(para_id.to_owned())
                    .or_default()
                    .push(raw + (start - span.start)..raw + (end - span.start));
            }
        }
    }
    if selected.by_paragraph.is_empty() {
        return Err(DocumentToolError::new(
            "INVALID_RANGE",
            "the range selects no text",
        ));
    }
    Ok(selected)
}

fn select<'a>(
    map: &'a DocxLayoutMap,
    anchor: &Anchor,
    selection: Option<&StoryUnits>,
) -> Result<Vec<&'a PageFragment>> {
    let (story, para_id) = match anchor {
        Anchor::Paragraph(target) => (&target.story, &target.para_id),
        Anchor::Range(range) => (&range.story, &range.start.para_id),
    };
    let found: Vec<_> = map
        .fragments
        .iter()
        .filter(|fragment| !matches!(fragment.slice, FragmentSlice::Text { .. }))
        .filter(|fragment| {
            paragraph_of(fragment).is_some_and(|(fragment_story, id)| {
                fragment_story == story.as_str()
                    && selection.map_or(id == para_id.as_str(), |selection| {
                        selection.by_paragraph.contains_key(id)
                    })
            })
        })
        .collect();
    if found.is_empty() {
        return Err(Error::ParagraphNotFound(para_id.clone()).into());
    }
    Ok(found)
}

#[cfg(test)]
mod tests {
    use super::*;

    #[test]
    fn lines_in_different_blocks_stay_separate() {
        let left = DocAttrs {
            block_key: Some("left".into()),
            line_index: Some(0),
            ..DocAttrs::default()
        };
        let right = DocAttrs {
            block_key: Some("right".into()),
            ..left.clone()
        };
        assert!(!same_line(&left, &right));
    }

    #[test]
    fn paragraphs_reuse_the_page_story_hit_index() {
        let page: DisplayPage = serde_json::from_value(serde_json::json!({
            "pageIndex": 0, "width": 816, "height": 1056, "primitives": [],
        }))
        .unwrap();
        let body = StoryOccurrence {
            id: "p0.body.s0".to_owned(),
            page_index: 0,
            story: "body".to_owned(),
            part: None,
            section_index: Some(0),
            region: OccurrenceRegion::Body,
        };
        let next_section = StoryOccurrence {
            id: "p0.body.s1".to_owned(),
            section_index: Some(1),
            ..body.clone()
        };
        let mut indexes = HashMap::new();
        let index = page_range_index(&mut indexes, &body, &page).unwrap() as *const _;
        for _ in 1..500 {
            let reused = page_range_index(&mut indexes, &next_section, &page).unwrap() as *const _;
            assert_eq!(reused, index);
        }
        assert_eq!(indexes.len(), 1);
    }
}
