use betteroffice_pptx::{Presentation, Primitive, RenderedPng, RenderedSlide, TextRange};

use super::{Anchor, PptxAgentPresentation};
use crate::crop::CropPlan;
use crate::render::{image_warnings, union};
use crate::{DocumentToolError, PageRect, Rect, RenderAround, RenderedArea, Result};

const LINE_PX: f64 = 16.0;

pub(super) fn rect(bounds: [f32; 4]) -> Rect {
    Rect {
        x: f64::from(bounds[0]),
        y: f64::from(bounds[1]),
        width: f64::from(bounds[2]),
        height: f64::from(bounds[3]),
    }
}

fn owns_story(primitives: &[Primitive], range: &TextRange) -> bool {
    primitives.iter().any(|primitive| match primitive {
        Primitive::TextBox {
            shape_id, story_id, ..
        } => {
            shape_id.as_deref() == Some(range.shape_id.as_str())
                && story_id.as_deref() == Some(range.story_id.as_str())
        }
        Primitive::Table { primitives, .. } | Primitive::Chart { primitives, .. } => {
            owns_story(primitives, range)
        }
        _ => false,
    })
}

pub(super) fn anchor_slide(presentation: &Presentation, anchor: &Anchor) -> Result<(usize, u32)> {
    let slide_id = match anchor {
        Anchor::Shape(target) => &target.slide_id,
        Anchor::Text(range) => &range.slide_id,
    };
    let ids = presentation.slide_ids()?;
    let slide = ids.iter().position(|id| id == slide_id).ok_or_else(|| {
        DocumentToolError::new("UNKNOWN_SLIDE", format!("slide {slide_id} does not exist"))
    })?;
    if let Anchor::Text(range) = anchor
        && let Ok(story) = presentation.story(&range.story_id)
        && range.end >= story.length
    {
        return Err(DocumentToolError::new(
            "INVALID_RANGE",
            "the text range ends past the end of the story",
        ));
    }
    Ok((slide, ids.len() as u32))
}

pub(super) fn locate_in(
    rendered: &RenderedSlide,
    slide: usize,
    anchor: &Anchor,
) -> Result<PageRect> {
    let rects = match anchor {
        Anchor::Shape(target) => {
            let frame = rendered.shape_bounds(&target.shape_id).ok_or_else(|| {
                DocumentToolError::new("UNKNOWN_SHAPE", "the anchor is not shown on the slide")
            })?;
            vec![rect(frame)]
        }
        Anchor::Text(range) => {
            if range.start > range.end {
                return Err(DocumentToolError::new(
                    "INVALID_RANGE",
                    "the text range ends before it starts",
                ));
            }
            if !owns_story(&rendered.display_list.primitives, range) {
                let code = if rendered.shape_bounds(&range.shape_id).is_some() {
                    "UNKNOWN_STORY"
                } else {
                    "UNKNOWN_SHAPE"
                };
                return Err(DocumentToolError::new(
                    code,
                    "the story is not shown on the named shape",
                ));
            }
            rendered
                .story_bounds(&range.story_id, range.start, range.end)
                .into_iter()
                .map(rect)
                .collect()
        }
    };
    if rects.is_empty() {
        return Err(DocumentToolError::new(
            "INVALID_RANGE",
            "the anchor is not shown on the slide",
        ));
    }
    Ok(PageRect {
        page: slide as u32 + 1,
        bounds: union(&rects),
        rects,
    })
}

pub(super) fn plan(
    request: &RenderAround<Anchor>,
    rendered: &RenderedSlide,
    hit: &PageRect,
) -> Result<CropPlan> {
    let line = matches!(request.anchor, Anchor::Shape(_)).then_some(LINE_PX);
    let width = rendered.display_list.width;
    let height = rendered.display_list.height;
    let size = (f64::from(width), f64::from(height));
    request.plan(hit, line, size, |scale| {
        let extent = |size: f32| (size * scale).ceil() as u32;
        (extent(width), extent(height))
    })
}

pub(super) fn paint_area(
    paint: &dyn Fn(f32) -> betteroffice_pptx::Result<RenderedPng>,
    plan: CropPlan,
    hit: PageRect,
    page_count: u32,
) -> Result<RenderedArea> {
    let page = paint(plan.scale)?;
    RenderedArea::from_page(&page.bytes, hit, page_count, plan, warnings(&page))
}

pub(super) fn warnings(page: &RenderedPng) -> Vec<String> {
    let mut warnings = image_warnings(page.skipped_images.saturating_sub(page.unavailable_images));
    match page.unavailable_images {
        0 => {}
        1 => warnings.push("1 image was unavailable.".into()),
        n => warnings.push(format!("{n} images were unavailable.")),
    }
    if !page.substitutions.is_empty() {
        warnings.push("Preview uses the presentation engine and bundled substitute fonts.".into());
    }
    warnings
}

impl PptxAgentPresentation {
    pub fn locate(&self, anchor: &Anchor) -> Result<PageRect> {
        let (slide, _) = anchor_slide(&self.presentation, anchor)?;
        self.presentation
            .with_rendered_slide(slide, |rendered, _| locate_in(rendered, slide, anchor))
    }

    pub fn render_around(&self, request: &RenderAround<Anchor>) -> Result<RenderedArea> {
        let (slide, page_count) = anchor_slide(&self.presentation, &request.anchor)?;
        self.presentation
            .with_rendered_slide(slide, |rendered, paint| {
                let hit = locate_in(rendered, slide, &request.anchor)?;
                let plan = plan(request, rendered, &hit)?;
                paint_area(paint, plan, hit, page_count)
            })
    }
}
