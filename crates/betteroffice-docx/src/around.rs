//! Where an anchor lies on the pages, and a crop of a page around it.

use std::collections::hash_map::Entry;
use std::collections::{BTreeMap, HashMap, HashSet};
use std::mem::{Discriminant, discriminant};
use std::ops::Range;
use std::rc::Rc;

use betteroffice_fonts::FontPolicy;
use docx_edit::bridge::{RenderEnv, yrs_doc_to_mapped_layout_blocks};
use docx_edit::structured::{
    Anchor, DocxLayoutMap, FragmentSlice, OccurrenceRegion, PageExportOptions, PageFragment,
    RevisionView, StoryOccurrence, StorySelection,
};
use docx_edit::{EditFailureCode, EditTextView, ReadParagraphsRequest, SegmentContent, TextRange};
use docx_layout::display_list::{DisplayList, DisplayPage, DocAttrs, Primitive};
use docx_layout::footnotes::SectionNoteNumbering;
use docx_layout::hit::{RangeRectIndex, caret_rect, note_primitives};
use docx_layout::regions::RegionLayoutInput;
use docx_parse::s9::S9ParseOptions;
use serde::{Deserialize, Serialize};

use crate::font::BackstopFonts;
use crate::requirements::{json_error, layout_package, render_error};
use crate::{Document, Error, RenderOptions, RenderedPage, Result};

/// A rectangle in CSS pixels from the page's top-left corner.
#[derive(Debug, Clone, Copy, PartialEq, Serialize, Deserialize)]
pub struct Rect {
    pub x: f64,
    pub y: f64,
    pub width: f64,
    pub height: f64,
}

/// Context kept around the anchor on every side.
#[derive(Debug, Clone, Copy, PartialEq, Serialize, Deserialize)]
#[serde(tag = "unit", content = "amount", rename_all = "camelCase")]
pub enum Margin {
    /// CSS pixels.
    Px(f64),
    /// Multiples of the height of the anchor's tallest line.
    Lines(f64),
}

/// Where an anchor lies on one page.
#[derive(Debug, Clone, PartialEq, Serialize, Deserialize)]
pub struct PageRect {
    pub page: u32,
    /// The union of `rects`.
    pub bounds: Rect,
    /// One rectangle per line of text, or frame, the anchor occupies on the page.
    pub rects: Vec<Rect>,
}

/// What to render and how much context to keep.
#[derive(Debug, Clone, PartialEq, Serialize, Deserialize)]
pub struct RenderAround {
    /// A paragraph or a text range, as the structured export addresses them.
    pub anchor: Anchor,
    pub margin: Margin,
    pub scale: f32,
    pub max_width: Option<u32>,
    pub max_height: Option<u32>,
}

/// One page's crop around the anchor.
#[derive(Debug, Clone, PartialEq)]
pub struct RenderedArea {
    pub png: Vec<u8>,
    pub page: Option<u32>,
    /// The crop in page CSS pixels, snapped to whole pixels of `scale`.
    pub bounds: Rect,
    /// The anchor's rectangles on this page, in page CSS pixels.
    pub anchor_bounds: Vec<Rect>,
    /// The scale the page was rendered at: the request's, lowered to fit `max_width`/`max_height`.
    pub scale: f32,
    pub skipped_images: usize,
    pub skipped_pictures: Vec<docx_raster::SkippedPicture>,
    pub skipped_effects: BTreeMap<String, usize>,
}

struct Found {
    hits: Vec<(PageRect, (f64, f64))>,
    lists: Vec<(usize, Rc<DisplayList>)>,
    aliases: BackstopFonts,
}

impl Document {
    /// The pages `anchor` lies on and its rectangles on each, in page order.
    pub fn locate(&self, anchor: &Anchor) -> Result<Vec<PageRect>> {
        let found = self.through_engine(anchor, false, Ok)?;
        Ok(found.hits.into_iter().map(|(hit, _)| hit).collect())
    }

    /// One crop per page the anchor lies on, each the anchor plus `margin`, clamped to the page,
    /// cut from the page rendered at the effective scale.
    pub fn render_around(&self, request: &RenderAround) -> Result<Vec<RenderedArea>> {
        if !request.scale.is_finite() || request.scale <= 0.0 {
            return Err(Error::Render("scale must be finite and positive".into()));
        }
        self.through_engine(&request.anchor, true, |found| {
            let mut areas = Vec::with_capacity(found.hits.len());
            for ((hit, page_size), (page, list)) in found.hits.iter().zip(&found.lists) {
                areas.push(self.crop_page(
                    request,
                    hit,
                    *page_size,
                    *page,
                    list,
                    found.aliases.clone(),
                )?);
            }
            Ok(areas)
        })
    }

    fn crop_page(
        &self,
        request: &RenderAround,
        hit: &PageRect,
        page_size: (f64, f64),
        page: usize,
        list: &DisplayList,
        aliases: BackstopFonts,
    ) -> Result<RenderedArea> {
        let line = hit.rects.iter().map(|rect| rect.height).fold(0.0, f64::max);
        let (margin, unit) = match request.margin {
            Margin::Px(px) => (px, 1.0),
            Margin::Lines(lines) => (lines, line),
        };
        if !margin.is_finite() || margin < 0.0 {
            return Err(Error::Render(
                "margin must be finite and nonnegative".into(),
            ));
        }
        let bounds = hit.bounds;
        let surface = list
            .pages
            .get(page)
            .ok_or_else(|| Error::Render("page could not be built".into()))?;
        let surface_width = surface.width.as_f64().unwrap_or_default();
        let surface_height = surface.height.as_f64().unwrap_or_default();
        let plan = ooxml_raster::plan_crop(
            [bounds.x, bounds.y, bounds.width, bounds.height],
            margin * unit,
            page_size,
            request.scale,
            request.max_width,
            request.max_height,
            |scale| {
                let extent = |size: f64| {
                    if scale == 1.0 {
                        (size as f32).ceil() as u32
                    } else {
                        (size * f64::from(scale)).ceil() as u32
                    }
                };
                (extent(surface_width), extent(surface_height))
            },
        )
        .map_err(Error::Render)?;
        let RenderedPage {
            bytes,
            skipped_images,
            skipped_pictures,
            skipped_effects,
            ..
        } = self.render_display_list_scaled(
            list,
            page,
            &RenderOptions {
                scale: plan.scale,
                ..RenderOptions::default()
            },
            aliases,
            None,
        )?;
        let png = ooxml_raster::crop_png(&bytes, plan.x, plan.y, plan.width, plan.height)
            .map_err(Error::Render)?;
        let [x, y, width, height] = plan.bounds;
        Ok(RenderedArea {
            png,
            page: Some(hit.page),
            bounds: Rect {
                x,
                y,
                width,
                height,
            },
            anchor_bounds: hit.rects.clone(),
            scale: plan.scale,
            skipped_images,
            skipped_pictures,
            skipped_effects,
        })
    }

    /// Lays the document out the way [`Document::render_png`] does, finds `anchor` among the page
    /// fragments, and, when `with_lists`, builds the display list of each page it lies on.
    fn through_engine<R>(
        &self,
        anchor: &Anchor,
        with_lists: bool,
        finish: impl FnOnce(Found) -> Result<R>,
    ) -> Result<R> {
        docx_parse::nesting::with_nesting_stack(self.nesting_depth, || {
            if self.renders_from_model() {
                let package = layout_package(self.model())?;
                let engine = docx_edit::EngineSession::new(1);
                docx_edit::seed_from_parsed_docx(
                    engine.doc(),
                    self.envelope(),
                    self.original_parts.clone(),
                    self.source_bytes(),
                    self.source_depth,
                )
                .map_err(render_error)?;
                let (found, aliases, _) = self.seeded_display_list(
                    &engine,
                    &package,
                    FontPolicy::default(),
                    |request, chains| {
                        if engine
                            .layout_document_with_regions_retained(request)
                            .is_err()
                        {
                            return Ok(None);
                        }
                        find(&engine, chains, request, anchor, with_lists, None)
                    },
                )?;
                let found = found.map(|found| Found { aliases, ..found });
                if let Some(found) = found {
                    return finish(found);
                }
            }
            let bytes = self.save()?;
            let (parsed, parts, depth) = docx_parse::s9::parse_docx_s9_wire_parts_with_depth(
                &bytes,
                S9ParseOptions {
                    detect_variables: false,
                    source_ordinals: true,
                    ..Default::default()
                },
                &self.parse_limits,
            )?;
            docx_parse::nesting::with_nesting_stack(depth, || {
                let package = serde_json::to_value(&parsed.document.package).map_err(json_error)?;
                let engine = docx_edit::EngineSession::new(1);
                docx_edit::seed_from_parsed_docx(engine.doc(), parsed, parts, &bytes, depth)
                    .map_err(render_error)?;
                let (found, aliases, _) = self.seeded_display_list(
                    &engine,
                    &package,
                    FontPolicy::default(),
                    |request, chains| {
                        let display = if with_lists || matches!(anchor, Anchor::Range(_)) {
                            let output = engine
                                .layout_document_with_regions_json(request)
                                .map_err(render_error)?;
                            let mut output: serde_json::Value =
                                docx_parse::json::reparse_scanned_model(&output, depth).map_err(
                                    |error| match error {
                                        docx_parse::ParseError::Canonical(message) => {
                                            Error::Render(message)
                                        }
                                        error => error.into(),
                                    },
                                )?;
                            output["fontChains"] = serde_json::json!(chains);
                            Some(Rc::new(
                                docx_layout::build_display_list_from_layout(output)
                                    .map_err(Error::Render)?,
                            ))
                        } else {
                            engine
                                .layout_document_with_regions_retained(request)
                                .map_err(render_error)?;
                            None
                        };
                        find(&engine, chains, request, anchor, with_lists, display)
                    },
                )?;
                let found = found.map(|found| Found { aliases, ..found });
                finish(found.ok_or_else(|| Error::Render("page could not be built".into()))?)
            })
        })
    }
}

fn find(
    engine: &docx_edit::EngineSession,
    chains: &BTreeMap<String, Vec<u32>>,
    request: &str,
    anchor: &Anchor,
    with_lists: bool,
    saved_display: Option<Rc<DisplayList>>,
) -> Result<Option<Found>> {
    let needs_display = with_lists || matches!(anchor, Anchor::Range(_));
    let strict = needs_display && saved_display.is_none();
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
        .map_err(|refusal| Error::Render(refusal.failure.message))?
        .content;
    if export.structured.truncated || export.layout.truncated {
        return Err(Error::ResourceLimit(
            "document exceeds the structured export limits for locating anchors".into(),
        ));
    }
    let map = export.layout;
    let selection = match anchor {
        Anchor::Range(range) => Some(selected_units(engine.doc(), range)?),
        _ => None,
    };
    let mut pages = BTreeMap::<_, Vec<_>>::new();
    for fragment in select(&map, anchor, selection.as_ref())? {
        pages.entry(fragment.page_index).or_default().push(fragment);
    }
    let occurrences: HashMap<_, _> = map
        .occurrences
        .iter()
        .map(|occurrence| (occurrence.id.as_str(), occurrence))
        .collect();
    let mut geometry = RangeGeometry {
        engine,
        request,
        positions: HashMap::new(),
    };
    let mut hits = Vec::new();
    let mut lists = Vec::new();
    for (page_index, fragments) in pages {
        let page = page_index as usize;
        let display = if let Some(list) = &saved_display {
            Some(Rc::clone(list))
        } else if needs_display {
            let (list, unreadable) = match engine.retained_page_display_list(chains, page) {
                Ok(result) => result,
                Err(_) if strict => return Ok(None),
                Err(error) => return Err(Error::Render(error)),
            };
            if strict && !unreadable.is_empty() {
                return Ok(None);
            }
            Some(Rc::new(list))
        } else {
            None
        };
        let mut indexes = HashMap::new();
        let mut blocks = HashMap::<_, Vec<Rect>>::new();
        for fragment in fragments {
            let block = blocks.entry((&fragment.occurrence_id, &fragment.block_id));
            if let Some(selection) = &selection {
                let Entry::Vacant(block) = block else {
                    continue;
                };
                let (story, para_id) = paragraph_of(fragment).expect("a range selects paragraphs");
                let occurrence = occurrences
                    .get(fragment.occurrence_id.as_str())
                    .ok_or_else(|| Error::Render("fragment names an unknown occurrence".into()))?;
                let display_page = display
                    .as_ref()
                    .and_then(|list| list.pages.get(page))
                    .ok_or_else(|| Error::Render("page could not be built".into()))?;
                block.insert(geometry.rects(
                    &mut indexes,
                    occurrence,
                    display_page,
                    story,
                    para_id,
                    selection,
                )?);
            } else if let Some(geometry) = &fragment.geometry {
                block
                    .or_default()
                    .extend(geometry.rects.iter().map(|rect| Rect {
                        x: rect.x,
                        y: rect.y,
                        width: rect.width,
                        height: rect.height,
                    }));
            }
        }
        let mut rects: Vec<_> = blocks.into_values().flat_map(merge_lines).collect();
        if rects.is_empty() {
            continue;
        }
        rects.sort_by(rect_order);
        let size = map
            .pages
            .get(page)
            .filter(|record| record.page_index == page_index)
            .ok_or_else(|| Error::Render("fragment names an unknown page".into()))?
            .size;
        hits.push((
            PageRect {
                page: page_index,
                bounds: union(&rects),
                rects,
            },
            (size.width, size.height),
        ));
        if with_lists {
            drop(indexes);
            lists.push((page, display.expect("a render builds the display list")));
        }
    }
    if hits.is_empty() {
        return Err(Error::ParagraphNotFound(
            "anchor has no placed content".into(),
        ));
    }
    Ok(Some(Found {
        hits,
        lists,
        aliases: BackstopFonts::new(),
    }))
}

fn union(rects: &[Rect]) -> Rect {
    let left = rects
        .iter()
        .map(|rect| rect.x)
        .fold(f64::INFINITY, f64::min);
    let top = rects
        .iter()
        .map(|rect| rect.y)
        .fold(f64::INFINITY, f64::min);
    let right = rects
        .iter()
        .map(|rect| rect.x + rect.width)
        .fold(f64::NEG_INFINITY, f64::max);
    let bottom = rects
        .iter()
        .map(|rect| rect.y + rect.height)
        .fold(f64::NEG_INFINITY, f64::max);
    Rect {
        x: left,
        y: top,
        width: right - left,
        height: bottom - top,
    }
}

fn rect_order(left: &Rect, right: &Rect) -> std::cmp::Ordering {
    left.y.total_cmp(&right.y).then(left.x.total_cmp(&right.x))
}

fn merge_lines(mut rects: Vec<Rect>) -> Vec<Rect> {
    const LINE_GAP: f64 = 2.0;
    rects.sort_by(rect_order);
    let mut lines = Vec::new();
    let mut active: Vec<Rect> = Vec::new();
    for mut rect in rects {
        let top = rect.y;
        active.retain(|line| {
            if line.y + line.height <= top {
                lines.push(*line);
            } else if (line.y + line.height).min(rect.y + rect.height) - top
                >= line.height.min(rect.height) / 2.0
                && line.x <= rect.x + rect.width + LINE_GAP
                && rect.x <= line.x + line.width + LINE_GAP
            {
                rect = union(&[rect, *line]);
            } else {
                return true;
            }
            false
        });
        active.push(rect);
    }
    lines.extend(active);
    lines
}

#[derive(Clone, Copy)]
enum CaretEdge {
    Leading,
    Trailing,
}

struct StoryUnits {
    by_paragraph: HashMap<String, Vec<Range<u32>>>,
    caret: Option<CaretEdge>,
}

type DisplayPositions = HashMap<String, Vec<(i64, i64)>>;
type PageRangeIndexes<'a> = HashMap<(Discriminant<OccurrenceRegion>, &'a str), RangeRectIndex<'a>>;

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
        selection: &StoryUnits,
    ) -> Result<Vec<Rect>> {
        let positions = match self.positions.entry(occurrence.story.clone()) {
            Entry::Occupied(entry) => entry.into_mut(),
            Entry::Vacant(entry) => {
                let request: RegionLayoutInput =
                    serde_json::from_str(self.request).map_err(json_error)?;
                let (_, regions, _, _, env, _) = request.split();
                let mut env: RenderEnv = serde_json::from_value(env).map_err(json_error)?;
                if regions.sections.len() <= 1 {
                    let line = regions.paragraph_spacing_line_px(0);
                    env.paragraph_spacing_line_px = (line != 16.0).then_some(line);
                    env.doc_grid_pitch_px = regions.doc_grid_snap_pitch_px(0);
                }
                env.note_numbering = SectionNoteNumbering::for_regions(&regions);
                let (_, map) =
                    yrs_doc_to_mapped_layout_blocks(self.engine.doc(), &occurrence.story, &env)
                        .map_err(|error| render_error(error.to_string()))?;
                let mut positions = DisplayPositions::new();
                for span in map.spans {
                    let (slot, id) = &map.paragraphs[span.paragraph as usize];
                    let Some(ranges) = selection
                        .by_paragraph
                        .get(id)
                        .filter(|_| map.stories[*slot as usize] == story)
                    else {
                        continue;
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
                if selection.caret.is_some() {
                    for (start, paragraph) in map.paragraph_blocks {
                        let (slot, id) = &map.paragraphs[paragraph as usize];
                        if map.stories[*slot as usize] == story
                            && selection
                                .by_paragraph
                                .get(id)
                                .is_some_and(Vec::is_empty)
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
        if let Some(edge) = selection.caret {
            let primitives = region_primitives(occurrence, page)
                .ok_or_else(|| Error::Render("anchor's page region could not be built".into()))?;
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
        Ok(positions
            .iter()
            .flat_map(|&(start, end)| index.rects(start, end))
            .map(|rect| Rect {
                x: rect.x,
                y: rect.y,
                width: rect.width,
                height: rect.height,
            })
            .collect())
    }
}

fn page_range_index<'page, 'index>(
    indexes: &'index mut PageRangeIndexes<'page>,
    occurrence: &'page StoryOccurrence,
    page: &'page DisplayPage,
) -> Result<&'index RangeRectIndex<'page>> {
    let key = (discriminant(&occurrence.region), occurrence.story.as_str());
    let index = match indexes.entry(key) {
        Entry::Occupied(entry) => entry.into_mut(),
        Entry::Vacant(entry) => {
            let primitives = region_primitives(occurrence, page)
                .ok_or_else(|| Error::Render("anchor's page region could not be built".into()))?;
            entry.insert(RangeRectIndex::new(primitives, occurrence.page_index as usize))
        }
    };
    Ok(index)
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
        Anchor::Paragraph { story, para_id } => Some((story, para_id)),
        Anchor::Range(range) => Some((&range.story, &range.start.para_id)),
        _ => None,
    }
}

fn selected_units(doc: &docx_edit::EditingDoc, range: &TextRange) -> Result<StoryUnits> {
    let units = doc.story_segment_units(&range.story)?;
    let (hidden, hidden_mark) = match range.view {
        EditTextView::Accepted => ("del", "pPrDel"),
        EditTextView::Original => ("ins", "pPrIns"),
    };
    fn active(value: impl Serialize) -> bool {
        serde_json::to_value(value).is_ok_and(|value| !value.is_null())
    }
    let physical: Vec<_> = units
        .iter()
        .filter_map(|unit| {
            let (last, contents) = unit.split_last()?;
            let SegmentContent::Pilcrow(mark) = &last.content else {
                return None;
            };
            let joins = last.attributes.get(hidden).is_some_and(active)
                || mark.values.get(hidden_mark).is_some_and(active);
            Some((contents, mark.para_id.as_str(), joins))
        })
        .collect();
    let surviving = if physical.iter().any(|&(_, _, joins)| joins) {
        let projected = doc
            .read_paragraphs(&ReadParagraphsRequest {
                story: Some(range.story.clone()),
                para_ids: None,
                view: range.view,
            })
            .map_err(|refusal| {
                if refusal.failure.code == EditFailureCode::LimitExceeded {
                    Error::ResourceLimit(refusal.failure.message)
                } else {
                    Error::Render(refusal.failure.message)
                }
            })?;
        Some(
            projected
                .paragraphs
                .into_iter()
                .map(|paragraph| paragraph.para_id)
                .collect::<HashSet<_>>(),
        )
    } else {
        None
    };
    let ends: Vec<_> = physical
        .iter()
        .enumerate()
        .filter_map(|(unit, &(_, para_id, _))| {
            surviving
                .as_ref()
                .is_none_or(|ids| ids.contains(para_id))
                .then_some((unit, para_id))
        })
        .collect();
    let position = |id: &str| {
        ends
            .iter()
            .position(|&(_, para_id)| para_id == id)
            .ok_or_else(|| Error::ParagraphNotFound(id.to_owned()))
    };
    let first = position(&range.start.para_id)?;
    let last = position(&range.end.para_id)?;
    if (first, range.start.offset) > (last, range.end.offset) {
        return Err(Error::Render("range end precedes its start".into()));
    }
    let mut selected = StoryUnits {
        by_paragraph: HashMap::new(),
        caret: None,
    };
    let mut raw = 0;
    let mut unit_start = 0;
    for (at, (unit_end, para_id)) in ends.into_iter().enumerate().take(last + 1) {
        let mut visible = Vec::new();
        let mut projected = 0;
        for &(unit, source, _) in &physical[unit_start..=unit_end] {
            let mut leading = true;
            for segment in unit {
                let (len, block) = match &segment.content {
                    SegmentContent::Text(text) => (text.encode_utf16().count() as u32, false),
                    SegmentContent::OtherEmbed { kind, .. } => (
                        1,
                        matches!(
                            kind.as_str(),
                            "table" | "blockSdt" | "pageBreak" | "columnBreak"
                        ),
                    ),
                    SegmentContent::Pilcrow(_) => unreachable!("unit ends at its paragraph mark"),
                };
                if at >= first && (!leading || !block) {
                    leading = false;
                    if !segment.attributes.get(hidden).is_some_and(active) {
                        visible.push((projected..projected + len, raw, source));
                        projected += len;
                    }
                }
                raw += len;
            }
            raw += 1;
        }
        unit_start = unit_end + 1;
        if at < first {
            continue;
        }
        let mut from = if at == first { range.start.offset } else { 0 };
        let mut to = if at == last {
            range.end.offset
        } else {
            projected
        };
        if from > projected || to > projected {
            return Err(Error::Render(
                "range offset exceeds paragraph length".into(),
            ));
        }
        if range.start == range.end {
            selected.caret = Some(if from == projected && projected > 0 {
                CaretEdge::Trailing
            } else {
                CaretEdge::Leading
            });
            if projected == 0 {
                selected
                    .by_paragraph
                    .insert(para_id.to_owned(), Vec::new());
                break;
            }
            from = from.min(projected - 1);
            to = from + 1;
        }
        for (span, raw, source) in visible {
            let start = span.start.max(from);
            let end = span.end.min(to);
            if start < end {
                selected
                    .by_paragraph
                    .entry(source.to_owned())
                    .or_default()
                    .push(raw + (start - span.start)..raw + (end - span.start));
            }
        }
    }
    Ok(selected)
}

fn select<'a>(
    map: &'a DocxLayoutMap,
    anchor: &Anchor,
    selection: Option<&StoryUnits>,
) -> Result<Vec<&'a PageFragment>> {
    let (story, para_id) = match anchor {
        Anchor::Paragraph { story, para_id } => (story, para_id),
        Anchor::Range(range) => (&range.story, &range.start.para_id),
        _ => {
            return Err(Error::Render(
                "anchor must be a paragraph or a range".into(),
            ));
        }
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
        return Err(Error::ParagraphNotFound(para_id.clone()));
    }
    Ok(found)
}

#[cfg(test)]
mod tests {
    use super::*;

    #[test]
    fn aligned_rectangles_in_different_columns_stay_separate() {
        let left = Rect {
            x: 96.0,
            y: 96.0,
            width: 40.0,
            height: 18.0,
        };
        let right = Rect { x: 440.0, ..left };
        assert_eq!(merge_lines(vec![right, left]), [left, right]);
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
