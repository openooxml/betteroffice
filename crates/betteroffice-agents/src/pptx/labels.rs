use std::collections::HashSet;

use betteroffice_pptx::{
    HitTestResult, Primitive, RenderedSlide, ShapeKind, ShapeTarget, SlideSnapshot, TextRange,
};
use serde::{Deserialize, Serialize};
use serde_json::json;

use super::reading::shapes;
use super::render_around::{rect, warnings};
use super::{Anchor, PptxAgentPresentation};
use crate::crop::{check_scale, check_size};
use crate::labels::{draw_labels, word_at, words};
use crate::render::union;
use crate::{DocumentToolError, LabeledArea, Rect, Region, RenderLabeled, RenderedArea, Result};

#[derive(Debug, Clone, Copy, PartialEq, Eq, Default, Serialize, Deserialize)]
#[serde(rename_all = "camelCase")]
pub enum LabelLevel {
    /// Each shape: `s1`, `s2` and on from the back to the front.
    #[default]
    Shape,
    /// Each paragraph with text: `p1`, `p2` and on, shape by shape. They count on this slide only,
    /// so the `ref` that `read` takes is another number.
    Paragraph,
}

impl PptxAgentPresentation {
    /// Renders a slide with a label on each shape or paragraph.
    pub fn render_labeled(
        &self,
        request: &RenderLabeled<LabelLevel>,
    ) -> Result<LabeledArea<RenderedArea, Anchor>> {
        check_scale(request.scale)?;
        let (slide, slide_id, page_count) = self.numbered_slide(request.page)?;
        self.presentation
            .with_rendered_slide(slide, |rendered, paint| {
                let list = &rendered.display_list;
                let pixels = |size: f32| (size * request.scale).ceil() as u32;
                check_size(pixels(list.width), pixels(list.height))?;
                let regions = self.regions(rendered, &slide_id, request.level)?;
                let page = paint(request.scale)?;
                let warnings = warnings(&page);
                let bounds = slide_rect(rendered);
                let png = draw_labels(
                    page.bytes,
                    bounds,
                    request.scale,
                    &regions,
                    &[],
                    request.style,
                )?;
                let area = RenderedArea::whole(
                    png,
                    (request.page, page_count),
                    bounds,
                    request.scale,
                    warnings,
                )?;
                Ok(LabeledArea { area, regions })
            })
    }

    /// The word or shape of the slide at a point, or `None` where there is none or only one of the
    /// layout or master. The point is in the units of `bounds`: `bounds.x + pixel / scale` for an
    /// image.
    pub fn hit_test(&self, page: u32, x: f64, y: f64) -> Result<Option<Anchor>> {
        let (slide, slide_id, _) = self.numbered_slide(page)?;
        self.presentation.with_rendered_slide(slide, |rendered, _| {
            if !slide_rect(rendered).contains(x, y) {
                return Ok(None);
            }
            let (shape_id, text) = match rendered.hit_test(x as f32, y as f32) {
                None => return Ok(None),
                Some(HitTestResult::Shape { shape_id }) => (shape_id, None),
                Some(HitTestResult::Text {
                    shape_id,
                    story_id,
                    position,
                }) => (shape_id, Some((story_id, position))),
            };
            let slide = self.slide(&slide_id)?;
            let Some(shape) = shapes(&slide).find(|shape| shape.id == shape_id) else {
                return Ok(None);
            };
            let shows = |story_id: &str, (start, end): (u32, u32)| {
                let lines = rendered.story_bounds(story_id, start, end);
                lines.into_iter().any(|line| rect(line).contains(x, y))
            };
            let word = match text {
                Some((story_id, caret)) => {
                    let text = self.presentation.story(&story_id)?.plain_text();
                    // The caret stands before or after the letter at the point.
                    let words = [Some(caret), caret.checked_sub(1)].into_iter().flatten();
                    let mut words = words.filter_map(|at| word_at(&text, at));
                    words
                        .find(|word| shows(&story_id, *word))
                        .map(|word| (story_id, word))
                }
                // A table is hit as a whole, whichever cell is at the point.
                None => {
                    let mut found = Vec::new();
                    for story in &shape.text_stories {
                        let text = story.plain_text();
                        if shows(&story.id, (0, text.encode_utf16().count() as u32)) {
                            let here = words(&text).filter(|word| shows(&story.id, *word));
                            found.extend(here.map(|word| (story.id.clone(), word)));
                        }
                    }
                    // In a turned table the boxes of two words can overlap.
                    found.pop().filter(|_| found.is_empty())
                }
            };
            Ok(Some(match word {
                Some((story_id, (start, end))) => Anchor::Text(TextRange {
                    slide_id,
                    shape_id,
                    story_id,
                    start,
                    end,
                }),
                None => Anchor::Shape(ShapeTarget { slide_id, shape_id }),
            }))
        })
    }

    /// The index and ID of the one-based slide `page`, and the number of slides.
    fn numbered_slide(&self, page: u32) -> Result<(usize, String, u32)> {
        let mut ids = self.presentation.slide_ids()?;
        let count = ids.len();
        let index = (page as usize).wrapping_sub(1);
        if index >= count {
            return Err(DocumentToolError {
                details: Some(json!({ "pageCount": count })),
                ..DocumentToolError::new(
                    "PAGE_OUT_OF_RANGE",
                    format!("Choose a slide from 1 to {count}."),
                )
            });
        }
        Ok((index, ids.swap_remove(index), count as u32))
    }

    /// A slide with the shapes an edit can name. What the layout and the master draw is not there.
    fn slide(&self, slide_id: &str) -> Result<SlideSnapshot> {
        let slides = self.presentation.snapshot()?.slides;
        let slide = slides.into_iter().find(|slide| slide.id == slide_id);
        slide.ok_or_else(|| DocumentToolError::engine("the slide is not in the deck"))
    }

    fn regions(
        &self,
        rendered: &RenderedSlide,
        slide_id: &str,
        level: LabelLevel,
    ) -> Result<Vec<Region<Anchor>>> {
        let slide = self.slide(slide_id)?;
        let own: HashSet<_> = shapes(&slide).map(|shape| shape.id.as_str()).collect();
        let mut painted = Vec::new();
        let mut seen = HashSet::new();
        collect(
            &rendered.display_list.primitives,
            level,
            &mut |shape, story| {
                let shape = match story {
                    None => owner(&own, shape),
                    Some(_) => own.contains(shape).then_some(shape),
                };
                if let Some(shape) = shape
                    && seen.insert((shape, story))
                {
                    painted.push((shape, story));
                }
            },
        );
        if level == LabelLevel::Shape {
            // What a vector picture paints does not name its shape.
            painted = shapes(&slide)
                .filter(|shape| {
                    shape.kind == ShapeKind::Picture || seen.contains(&(shape.id.as_str(), None))
                })
                .map(|shape| (shape.id.as_str(), None))
                .collect();
        }
        let mut regions = Vec::new();
        for (shape_id, story_id) in painted {
            let Some(bounds) = rendered.shape_bounds(shape_id) else {
                continue;
            };
            let Some(story_id) = story_id else {
                regions.push(Region {
                    label: format!("s{}", regions.len() + 1),
                    anchor: Anchor::Shape(ShapeTarget {
                        slide_id: slide_id.to_owned(),
                        shape_id: shape_id.to_owned(),
                    }),
                    bounds: rect(bounds),
                });
                continue;
            };
            let mut start = 0;
            for paragraph in self.presentation.story(story_id)?.paragraphs {
                let runs = paragraph.runs.iter();
                let length: usize = runs.map(|run| run.text.encode_utf16().count()).sum();
                let end = start + length as u32;
                let lines = rendered.story_bounds(story_id, start, end);
                if length > 0 && !lines.is_empty() {
                    let lines: Vec<_> = lines.into_iter().map(rect).collect();
                    regions.push(Region {
                        label: format!("p{}", regions.len() + 1),
                        anchor: Anchor::Text(TextRange {
                            slide_id: slide_id.to_owned(),
                            shape_id: shape_id.to_owned(),
                            story_id: story_id.to_owned(),
                            start,
                            end,
                        }),
                        bounds: union(&lines),
                    });
                }
                start = end + 1;
            }
        }
        Ok(regions)
    }
}

/// The shape of the slide that paints `id`: SmartArt paints its parts as `<frame>:<n>`.
fn owner<'a>(own: &HashSet<&str>, mut id: &'a str) -> Option<&'a str> {
    while !own.contains(id) {
        id = id.rsplit_once(':')?.0;
    }
    Some(id)
}

fn slide_rect(rendered: &RenderedSlide) -> Rect {
    let list = &rendered.display_list;
    rect([0.0, 0.0, list.width, list.height])
}

/// Visits the shapes in paint order, or their stories for [`LabelLevel::Paragraph`].
fn collect<'a>(
    primitives: &'a [Primitive],
    level: LabelLevel,
    visit: &mut impl FnMut(&'a str, Option<&'a str>),
) {
    for primitive in primitives {
        let (shape_id, story_id) = match primitive {
            Primitive::TextBox {
                shape_id, story_id, ..
            } => (shape_id, story_id.as_deref()),
            Primitive::Shape { shape_id, .. }
            | Primitive::Image { shape_id, .. }
            | Primitive::Placeholder { shape_id, .. }
            | Primitive::Chart { shape_id, .. }
            | Primitive::Table { shape_id, .. } => (shape_id, None),
        };
        match (level, shape_id, story_id) {
            (LabelLevel::Shape, Some(shape_id), _) => visit(shape_id, None),
            (LabelLevel::Paragraph, Some(shape_id), Some(_)) => visit(shape_id, story_id),
            _ => {}
        }
        if let Primitive::Table { primitives, .. } | Primitive::Chart { primitives, .. } = primitive
        {
            collect(primitives, level, visit);
        }
    }
}

#[cfg(test)]
mod tests {
    use super::owner;

    #[test]
    fn parts_of_smart_art_belong_to_its_frame() {
        let own = ["slide:1:2", "slide:1:2:0"].into();
        assert_eq!(owner(&own, "slide:1:2:1:4"), Some("slide:1:2"));
        assert_eq!(owner(&own, "slide:1:2:0"), Some("slide:1:2:0"));
        assert_eq!(owner(&own, "master:part:2"), None);
    }
}
