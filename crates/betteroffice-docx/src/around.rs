//! Where an anchor lies on the pages, and a crop of a page around it.

use std::collections::{BTreeMap, HashMap};

use docx_edit::structured::{
    Anchor, DocxLayoutMap, FragmentSlice, GeometryRect, PageExportOptions, PageFragment,
    RevisionView, StorySelection,
};
use docx_layout::display_list::{DisplayList, DisplayPage, Primitive};
use docx_parse::s9::S9ParseOptions;
use serde::{Deserialize, Serialize};

use crate::render::{layout_package, render_error};
use crate::{Document, Error, ParseLimits, RenderedPage, Result};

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
    lists: Vec<(usize, DisplayList)>,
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
                areas.push(self.crop_page(request, hit, *page_size, *page, list)?);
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
    ) -> Result<RenderedArea> {
        let line = hit.rects.iter().map(|rect| rect.height).fold(0.0, f64::max);
        let margin = match request.margin {
            Margin::Px(px) => px,
            Margin::Lines(lines) => lines * line,
        }
        .max(0.0);
        let bounds = hit.bounds;
        let target = [
            bounds.x - margin,
            bounds.y - margin,
            bounds.width + 2.0 * margin,
            bounds.height + 2.0 * margin,
        ];
        let plan = ooxml_raster::plan_crop(
            target,
            page_size,
            request.scale,
            request.max_width,
            request.max_height,
            |scale| {
                let extent =
                    |size: f64| (size * f64::from(scale)).ceil().min(f64::from(u32::MAX)) as u32;
                (extent(page_size.0), extent(page_size.1))
            },
        )
        .map_err(Error::Render)?;
        let RenderedPage {
            bytes,
            skipped_images,
            skipped_pictures,
            skipped_effects,
        } = self.render_display_list_scaled(list, page, plan.scale)?;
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
                let found = self.seeded_display_list(&engine, &package, |request, chains| {
                    engine
                        .layout_document_with_regions_retained(request)
                        .map_err(render_error)?;
                    find(&engine, chains, anchor, with_lists, true)
                })?;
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
                &ParseLimits::default(),
            )?;
            docx_parse::nesting::with_nesting_stack(depth, || {
                let package = serde_json::to_value(&parsed.document.package)
                    .map_err(|error| Error::Render(error.to_string()))?;
                let engine = docx_edit::EngineSession::new(1);
                docx_edit::seed_from_parsed_docx(engine.doc(), parsed, parts, &bytes, depth)
                    .map_err(render_error)?;
                let found = self.seeded_display_list(&engine, &package, |request, chains| {
                    engine
                        .layout_document_with_regions_retained(request)
                        .map_err(render_error)?;
                    find(&engine, chains, anchor, with_lists, false)
                })?;
                finish(found.ok_or_else(|| Error::Render("page could not be built".into()))?)
            })
        })
    }
}

/// The anchor's pages, or `None` when `strict` and a page's display list left content unpainted.
fn find(
    engine: &docx_edit::EngineSession,
    chains: &BTreeMap<String, Vec<u32>>,
    anchor: &Anchor,
    with_lists: bool,
    strict: bool,
) -> Result<Option<Found>> {
    let options = PageExportOptions {
        stories: Some(vec![
            StorySelection::Body,
            StorySelection::Headers,
            StorySelection::Footers,
            StorySelection::Footnotes,
            StorySelection::Endnotes,
        ]),
        include_geometry: Some(true),
        ..PageExportOptions::new(RevisionView::Markup)
    };
    let map = engine
        .export_structured_with_pages(&options)
        .map_err(|refusal| Error::Render(refusal.failure.message))?
        .content
        .layout;
    let mut hits: Vec<(PageRect, (f64, f64))> = Vec::new();
    let mut page_lists: HashMap<u32, Option<DisplayList>> = HashMap::new();
    for (fragment, wanted) in select(&map, anchor)? {
        let Some(geometry) = &fragment.geometry else {
            continue;
        };
        let rects = match (wanted, &fragment.slice) {
            (Some((from, to)), FragmentSlice::Text { range })
                if from > range.start.offset || to < range.end.offset =>
            {
                let list = page_lists
                    .entry(fragment.page_index)
                    .or_insert_with(|| {
                        engine
                            .retained_page_display_list(chains, fragment.page_index as usize)
                            .ok()
                            .map(|(list, _)| list)
                    })
                    .as_ref();
                list.and_then(|list| {
                    lines_of_range(
                        list.pages.get(fragment.page_index as usize)?,
                        &range.start.para_id,
                        &geometry.rects,
                        (range.start.offset, range.end.offset),
                        (from, to),
                    )
                })
                .unwrap_or_else(|| geometry.rects.clone())
            }
            _ => geometry.rects.clone(),
        };
        let at = match hits
            .iter()
            .position(|(hit, _)| hit.page == fragment.page_index)
        {
            Some(at) => at,
            None => {
                let size = map
                    .pages
                    .iter()
                    .find(|page| page.page_index == fragment.page_index)
                    .map(|page| (page.size.width, page.size.height))
                    .ok_or_else(|| Error::Render("fragment names an unknown page".into()))?;
                let empty = Rect {
                    x: 0.0,
                    y: 0.0,
                    width: 0.0,
                    height: 0.0,
                };
                hits.push((
                    PageRect {
                        page: fragment.page_index,
                        bounds: empty,
                        rects: Vec::new(),
                    },
                    size,
                ));
                hits.len() - 1
            }
        };
        hits[at].0.rects.extend(rects.iter().map(|rect| Rect {
            x: rect.x,
            y: rect.y,
            width: rect.width,
            height: rect.height,
        }));
    }
    hits.retain(|(hit, _)| !hit.rects.is_empty());
    hits.sort_by_key(|(hit, _)| hit.page);
    for (hit, _) in &mut hits {
        hit.bounds = union(&hit.rects);
    }
    if hits.is_empty() {
        return Err(Error::ParagraphNotFound(
            "anchor has no placed content".into(),
        ));
    }
    let mut lists = Vec::new();
    if with_lists {
        for (hit, _) in &hits {
            let page = hit.page as usize;
            let (list, unreadable) = engine
                .retained_page_display_list(chains, page)
                .map_err(Error::Render)?;
            if strict && !unreadable.is_empty() {
                return Ok(None);
            }
            lists.push((page, list));
        }
    }
    Ok(Some(Found { hits, lists }))
}

/// The lines of a text fragment that show offsets `wanted`, out of `rects`, its lines on the
/// page. Each line's document positions come from the text painted inside it, and the fragment's
/// offsets are taken to run along those positions. `None` when the page paints no such text.
fn lines_of_range(
    page: &DisplayPage,
    para_id: &str,
    rects: &[GeometryRect],
    span: (u32, u32),
    wanted: (u32, u32),
) -> Option<Vec<GeometryRect>> {
    let bands = page
        .header
        .iter()
        .map(|band| &band.primitives)
        .chain(page.footer.iter().map(|band| &band.primitives))
        .chain(page.note_areas.iter().map(|area| &area.primitives))
        .chain(std::iter::once(&page.primitives));
    let mut lines: Vec<Option<(i64, i64)>> = vec![None; rects.len()];
    for primitive in bands.flatten() {
        let located = match primitive {
            Primitive::Text(run) => run
                .x
                .as_f64()
                .zip(run.baseline_y.as_f64())
                .map(|origin| (&run.attrs, origin)),
            Primitive::GlyphRun(run) => run
                .glyphs
                .first()
                .map(|glyph| (&run.attrs, (glyph.x, glyph.y))),
            _ => None,
        };
        let Some((attrs, origin)) = located else {
            continue;
        };
        let (Some(start), Some(end)) = (attrs.doc_start, attrs.doc_end) else {
            continue;
        };
        if attrs.para_id.as_deref() != Some(para_id) {
            continue;
        }
        for (line, rect) in lines.iter_mut().zip(rects) {
            let inside = origin.0 >= rect.x - 1.0
                && origin.0 < rect.x + rect.width + 1.0
                && origin.1 > rect.y
                && origin.1 <= rect.y + rect.height + 1.0;
            if inside {
                *line = Some(line.map_or((start, end), |(lo, hi)| (lo.min(start), hi.max(end))));
            }
        }
    }
    let first = lines.iter().flatten().map(|line| line.0).min()?;
    let last = lines.iter().flatten().map(|line| line.1).max()?;
    let position = |offset: u32| (first + i64::from(offset.saturating_sub(span.0))).min(last);
    let (from, to) = (position(wanted.0), position(wanted.1.min(span.1)));
    let kept: Vec<GeometryRect> = rects
        .iter()
        .zip(&lines)
        .filter(|(_, line)| {
            line.is_some_and(|(lo, hi)| {
                if from == to {
                    lo <= from && from <= hi
                } else {
                    lo < to && hi > from
                }
            })
        })
        .map(|(rect, _)| *rect)
        .collect();
    (!kept.is_empty()).then_some(kept)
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

fn paragraph_of(fragment: &PageFragment) -> Option<(&str, &str)> {
    match &fragment.anchor {
        Anchor::Paragraph { story, para_id } => Some((story, para_id)),
        Anchor::Range(range) => Some((&range.story, &range.start.para_id)),
        _ => None,
    }
}

/// The paragraph-local text range an inline fragment shows on its page.
fn inline_span(fragment: &PageFragment) -> Option<(&str, u32, u32)> {
    match &fragment.slice {
        FragmentSlice::Text { range }
        | FragmentSlice::Atom {
            range: Some(range), ..
        } => Some((&range.start.para_id, range.start.offset, range.end.offset)),
        _ => None,
    }
}

/// The fragments, in layout order, that show `anchor`. A paragraph is every fragment of it; a range
/// is the inline fragments whose page portion overlaps it, so a page the range does not reach is
/// left out. Their geometry is the lines of that portion.
fn in_story<'a>(
    map: &'a DocxLayoutMap,
    story: &'a str,
) -> impl Iterator<Item = &'a PageFragment> + 'a {
    map.fragments
        .iter()
        .filter(move |fragment| paragraph_of(fragment).is_some_and(|(s, _)| s == story))
}

/// A fragment and the offsets of it a range asked for, or `None` for all of it.
type Selected<'a> = (&'a PageFragment, Option<(u32, u32)>);

fn select<'a>(map: &'a DocxLayoutMap, anchor: &'a Anchor) -> Result<Vec<Selected<'a>>> {
    let range = match anchor {
        Anchor::Paragraph { story, para_id } => {
            let found: Vec<_> = in_story(map, story)
                .filter(|fragment| paragraph_of(fragment).is_some_and(|(_, id)| id == para_id))
                .collect();
            return if found.is_empty() {
                Err(Error::ParagraphNotFound(para_id.clone()))
            } else {
                Ok(found.into_iter().map(|fragment| (fragment, None)).collect())
            };
        }
        Anchor::Range(range) => range,
        _ => {
            return Err(Error::Render(
                "anchor must be a paragraph or a range".into(),
            ));
        }
    };
    let mut order: HashMap<&str, usize> = HashMap::new();
    for (_, id) in in_story(map, &range.story).filter_map(paragraph_of) {
        let next = order.len();
        order.entry(id).or_insert(next);
    }
    let position = |id: &str| order.get(id).copied();
    let (Some(first), Some(last)) = (position(&range.start.para_id), position(&range.end.para_id))
    else {
        return Err(Error::ParagraphNotFound(range.start.para_id.clone()));
    };
    let caret = range.start == range.end;
    let found: Vec<Selected<'_>> = in_story(map, &range.story)
        .filter_map(|fragment| {
            let (id, start, end) = inline_span(fragment)?;
            let at = position(id)?;
            let from = if at == first { range.start.offset } else { 0 };
            let to = if at == last {
                range.end.offset
            } else {
                u32::MAX
            };
            let overlaps = at >= first
                && at <= last
                && if caret {
                    start <= from && from <= end
                } else {
                    start < to && end > from
                };
            overlaps.then_some((fragment, Some((from, to))))
        })
        .collect();
    if found.is_empty() {
        return Err(Error::ParagraphNotFound(range.start.para_id.clone()));
    }
    Ok(found)
}
