use std::collections::hash_map::Entry;
use std::collections::{BTreeMap, HashMap};

use betteroffice_docx::{Error, ParagraphTarget, RenderLayout, TextPosition, TextRange};
use docx_edit::{EditTextView, EditingDoc, SegmentContent, StorySegment};
use docx_layout::display_list::{DisplayList, DisplayPage, Primitive};
use docx_layout::hit::{HitRegion, HoverTarget, hit_test_regions, note_primitives};
use serde::{Deserialize, Serialize};

use super::render_around::{
    LineRangeIndex, active, attrs, extent, lower, page_surface, selected_in, shown, shown_text,
    warnings,
};
use super::{Anchor, DocxAgentDocument, names};
use crate::crop::check_scale;
use crate::labels::{draw_labels, word_at};
use crate::render::union;
use crate::{LabeledArea, Rect, Region, RenderLabeled, RenderedArea, Result};

#[derive(Debug, Clone, Copy, PartialEq, Eq, Default, Serialize, Deserialize)]
#[serde(rename_all = "camelCase")]
pub enum LabelLevel {
    /// Each paragraph with content on the page. `p12` is the 12th of the document's text, also on
    /// other pages; `h1`, `f1` and `n1` count those of headers, footers and notes on this page.
    #[default]
    Paragraph,
    /// Each picture on the page: `i1`, `i2` and on. One in a tracked change may have no anchor and
    /// is left out.
    Image,
}

impl DocxAgentDocument {
    /// Renders a page with a label on each paragraph or picture.
    pub fn render_labeled(
        &self,
        request: &RenderLabeled<LabelLevel>,
    ) -> Result<LabeledArea<RenderedArea, Anchor>> {
        check_scale(request.scale)?;
        let index = request.page.saturating_sub(1) as usize;
        self.document.with_render_layout(
            |layout| {
                let Some(display) = layout.display(&|page| page == index) else {
                    return Ok(None);
                };
                let surface = page_surface(&display, request.page)?;
                let mut regions = regions(layout, surface, index, request.level)?;
                let anchors = regions.iter_mut().map(|region| &mut region.anchor);
                names::in_document(&self.document, layout, anchors)?;
                Ok(Some((display, regions)))
            },
            |(display, regions), paint| {
                let surface = page_surface(&display, request.page)?;
                let mut page = paint(&display, index, request.scale)?;
                let bounds = Rect {
                    x: 0.0,
                    y: 0.0,
                    width: surface.width.as_f64().unwrap_or_default(),
                    height: surface.height.as_f64().unwrap_or_default(),
                };
                page.bytes = draw_labels(
                    page.bytes,
                    bounds,
                    request.scale,
                    &regions,
                    &[],
                    request.style,
                )?;
                let warnings = warnings(&page);
                let page_count = display.pages.len() as u32;
                let area = RenderedArea::whole(
                    page.bytes,
                    (request.page, page_count),
                    bounds,
                    request.scale,
                    warnings,
                )?;
                Ok(LabeledArea { area, regions })
            },
        )
    }

    /// The word, picture or paragraph shown at a point of a page, or `None` where the page is
    /// empty. The point is in the units of `bounds`: `bounds.x + pixel / scale` for an image.
    pub fn hit_test(&self, page: u32, x: f64, y: f64) -> Result<Option<Anchor>> {
        let index = page.saturating_sub(1) as usize;
        self.document.with_render_layout(
            |layout| {
                let Some(display) = layout.display(&|page| page == index) else {
                    return Ok(None);
                };
                let mut anchor = hit(layout, &display, page, x, y)?;
                names::in_document(&self.document, layout, &mut anchor)?;
                Ok(Some(anchor))
            },
            |anchor, _| Ok(anchor),
        )
    }
}

/// The part of a page that one story fills.
struct Band<'a> {
    story: String,
    prefix: char,
    primitives: &'a [Primitive],
}

fn bands<'a>(doc: &EditingDoc, page: &'a DisplayPage) -> Vec<Band<'a>> {
    let mut bands = vec![Band {
        story: "body".into(),
        prefix: 'p',
        primitives: &page.primitives,
    }];
    for (prefix, band) in [('h', &page.header), ('f', &page.footer)] {
        bands.extend(band.as_ref().map(|band| Band {
            story: doc.header_footer_story(&band.r_id),
            prefix,
            primitives: &band.primitives,
        }));
    }
    for area in &page.note_areas {
        let kind = match area.kind.as_deref() {
            Some("endnote") => "en",
            _ => "fn",
        };
        let notes = note_primitives(area).into_iter();
        bands.extend(notes.map(|(id, primitives)| Band {
            story: format!("{kind}:{id}"),
            prefix: 'n',
            primitives,
        }));
    }
    bands
}

fn regions(
    layout: &RenderLayout<'_>,
    page: &DisplayPage,
    index: usize,
    level: LabelLevel,
) -> Result<Vec<Region<Anchor>>> {
    let doc = layout.engine.doc();
    let mut counts = HashMap::new();
    let mut count = |prefix: char| {
        let count = counts.entry(prefix).or_insert(0);
        *count += 1;
        format!("{prefix}{count}")
    };
    let mut regions = Vec::new();
    let mut stories = HashMap::new();
    for band in bands(doc, page) {
        let map = lower(layout.engine, layout.request, &band.story)?;
        let lines = LineRangeIndex::new(band.primitives, index);
        let spans = band.primitives.iter().filter_map(|primitive| {
            let image = matches!(primitive, Primitive::Image(_));
            let start = attrs(primitive)?.doc_start?;
            let span = map.span_at(u64::try_from(start).ok()?)?;
            (level == LabelLevel::Paragraph || image).then_some(span)
        });
        if level == LabelLevel::Image {
            for span in spans {
                let rects = lines.rects(&[(span.pm_start as i64, span.pm_end as i64)]);
                let (story, _) = &map.paragraphs[span.paragraph as usize];
                let story = &map.stories[*story as usize];
                let units = match stories.entry(story.clone()) {
                    Entry::Occupied(units) => units.into_mut(),
                    Entry::Vacant(units) => units.insert(units_of(doc, story)?),
                };
                if let Some(range) = word(units, story, span.raw_start)
                    && !rects.is_empty()
                {
                    regions.push(Region {
                        label: count('i'),
                        anchor: Anchor::Range(range),
                        bounds: union(&rects),
                    });
                }
            }
            continue;
        }
        let mut paragraphs: BTreeMap<u32, Vec<(i64, i64)>> =
            spans.map(|span| (span.paragraph, Vec::new())).collect();
        for span in &map.spans {
            if let Some(ranges) = paragraphs.get_mut(&span.paragraph) {
                ranges.push((span.pm_start as i64, span.pm_end as i64));
            }
        }
        for (paragraph, ranges) in paragraphs {
            let rects = lines.rects(&ranges);
            if rects.is_empty() {
                continue;
            }
            let (story, para_id) = &map.paragraphs[paragraph as usize];
            regions.push(Region {
                label: match band.prefix {
                    'p' => format!("p{}", paragraph + 1),
                    prefix => count(prefix),
                },
                anchor: Anchor::Paragraph(ParagraphTarget {
                    story: map.stories[*story as usize].clone(),
                    para_id: para_id.clone(),
                }),
                bounds: union(&rects),
            });
        }
    }
    Ok(regions)
}

fn hit(
    layout: &RenderLayout<'_>,
    display: &DisplayList,
    page: u32,
    x: f64,
    y: f64,
) -> Result<Option<Anchor>> {
    let surface = page_surface(display, page)?;
    let index = page as usize - 1;
    let Some(hit) = hit_test_regions(display, index, x, y) else {
        return Ok(None);
    };
    let (Some(caret), doc) = (hit.pos, layout.engine.doc()) else {
        return Ok(None);
    };
    let note = |kind| format!("{kind}:{}", hit.note_id.unwrap_or_default());
    let story = match hit.region {
        HitRegion::Body => "body".into(),
        HitRegion::Header | HitRegion::Footer => {
            doc.header_footer_story(hit.r_id.as_deref().unwrap_or_default())
        }
        HitRegion::Footnote => note("fn"),
        HitRegion::Endnote => note("en"),
    };
    let Some(band) = bands(doc, surface)
        .into_iter()
        .find(|band| band.story == story)
    else {
        return Ok(None);
    };
    let map = lower(layout.engine, layout.request, &story)?;
    let lines = LineRangeIndex::new(band.primitives, index);
    let source = |paragraph: u32| {
        let (story, para_id) = &map.paragraphs[paragraph as usize];
        (&map.stories[*story as usize], para_id)
    };
    let whole = |paragraph: u32| {
        let (story, para_id) = source(paragraph);
        Anchor::Paragraph(ParagraphTarget {
            story: story.clone(),
            para_id: para_id.clone(),
        })
    };
    if hit.target == HoverTarget::Image
        && let Some(start) = in_front(band.primitives, index, x, y)
        && let Some(span) = map.span_at(start)
    {
        let story = source(span.paragraph).0;
        let range = word(&units_of(doc, story)?, story, span.raw_start);
        return Ok(Some(
            range.map_or_else(|| whole(span.paragraph), Anchor::Range),
        ));
    }
    // The caret stands before or after the letter at the point.
    let near = [caret, caret - 1].into_iter().filter_map(|at| {
        let at = u64::try_from(at).ok()?;
        Some((at, map.span_at(at)?))
    });
    let Some((_, nearest)) = near.clone().next() else {
        return Ok(None);
    };
    for (at, span) in near {
        let letter = lines.rects(&[(at as i64, at as i64 + 1)]);
        if letter.iter().any(|rect| rect.contains(x, y)) {
            let raw = match span.atom {
                true => span.raw_start,
                false => span.raw_start + (at - span.pm_start) as u32,
            };
            let story = source(span.paragraph).0;
            if let Some(range) = word(&units_of(doc, story)?, story, raw) {
                return Ok(Some(Anchor::Range(range)));
            }
        }
    }
    let ranges: Vec<_> = map
        .spans
        .iter()
        .filter(|span| span.paragraph == nearest.paragraph)
        .map(|span| (span.pm_start as i64, span.pm_end as i64))
        .collect();
    let rects = lines.rects(&ranges);
    if rects.is_empty() || !union(&rects).contains(x, y) {
        return Ok(None);
    }
    Ok(Some(whole(nearest.paragraph)))
}

/// The place in the document of the picture or filled drawing that is seen at a point.
fn in_front(primitives: &[Primitive], page: usize, x: f64, y: f64) -> Option<u64> {
    let (at, start) = primitives
        .iter()
        .enumerate()
        .rev()
        .find_map(|(at, primitive)| {
            let (attrs, [left, top, width, height]) = match primitive {
                Primitive::Image(image)
                    if image.opacity.as_ref().and_then(|value| value.as_f64()) != Some(0.0) =>
                {
                    (&image.attrs, [&image.x, &image.y, &image.w, &image.h])
                }
                Primitive::Shape(shape) if shape.fill.is_some() => {
                    (&shape.attrs, [&shape.x, &shape.y, &shape.w, &shape.h])
                }
                _ => return None,
            };
            let [left, top, width, height] =
                [left, top, width, height].map(|side| side.as_f64().unwrap_or_default());
            let bounds = Rect {
                x: left,
                y: top,
                width,
                height,
            };
            let start = u64::try_from(attrs.doc_start?).ok()?;
            bounds.contains(x, y).then_some((at, start))
        })?;
    let above = &primitives[at + 1..];
    let lines = LineRangeIndex::new(above, page);
    let mut texts = above
        .iter()
        .filter(|primitive| matches!(primitive, Primitive::Text(_) | Primitive::GlyphRun(_)))
        .filter_map(|primitive| attrs(primitive)?.doc_start.zip(attrs(primitive)?.doc_end));
    // One by one: together, the text on both sides of a picture reaches over it.
    let covered = texts.any(|text| lines.rects(&[text]).iter().any(|rect| rect.contains(x, y)));
    (!covered).then_some(start)
}

fn units_of(doc: &EditingDoc, story: &str) -> Result<Vec<Vec<StorySegment>>> {
    Ok(doc.story_segment_units(story).map_err(Error::from)?)
}

/// The word or object that holds the unit `raw` of a story, in the view that shows it.
fn word(units: &[Vec<StorySegment>], story: &str, raw: u32) -> Option<TextRange> {
    let mut start = 0;
    for unit in units {
        let Some((last, contents)) = unit.split_last() else {
            continue;
        };
        let end = start
            + contents
                .iter()
                .map(|segment| extent(segment).0)
                .sum::<u32>();
        if raw > end {
            start = end + 1;
            continue;
        }
        let SegmentContent::Pilcrow(mark) = &last.content else {
            break;
        };
        let holds =
            |segment: &StorySegment, from: u32| (from..from + extent(segment).0).contains(&raw);
        let mut from = start;
        let deleted = contents.iter().any(|segment| {
            let found = holds(segment, from);
            from += extent(segment).0;
            found && segment.attributes.get("del").is_some_and(active)
        });
        let view = match deleted {
            true => EditTextView::Original,
            false => EditTextView::Accepted,
        };
        let shown = shown(contents, view, start);
        let offset = shown.iter().find_map(|(span, from, segment)| {
            holds(segment, *from).then(|| span.start + raw - from)
        });
        let (from, to) = word_at(&shown_text(&shown), offset?)?;
        let position = |offset| TextPosition {
            para_id: mark.para_id.clone(),
            offset,
        };
        let range = TextRange {
            story: story.to_owned(),
            start: position(from),
            end: position(to),
            view,
        };
        // Some tracked paragraphs have no ranges that can be found again.
        return selected_in(units, &range).is_ok().then_some(range);
    }
    None
}
