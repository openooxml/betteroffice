//! Where an anchor lies on its slide, and a crop of the slide around it.

use pptx_render::{FontSubstitution, Primitive, RenderedSlide};
use serde::{Deserialize, Serialize};

use crate::{Error, FontPolicy, Presentation, RenderOptions, Result, ShapeTarget, TextRange};

/// Pixels one line of margin stands for when the anchor has no text line to measure.
const LINE_PX: f64 = 16.0;

/// A rectangle in slide CSS pixels from the slide's top-left corner.
#[derive(Debug, Clone, Copy, PartialEq, Serialize, Deserialize)]
pub struct Rect {
    pub x: f64,
    pub y: f64,
    pub width: f64,
    pub height: f64,
}

/// What to look at: a shape, or a range of the text of one.
#[derive(Debug, Clone, PartialEq, Serialize, Deserialize)]
#[serde(tag = "kind", rename_all = "camelCase")]
pub enum Anchor {
    Shape(ShapeTarget),
    Text(TextRange),
}

/// Context kept around the anchor on every side.
#[derive(Debug, Clone, Copy, PartialEq, Serialize, Deserialize)]
#[serde(tag = "unit", content = "amount", rename_all = "camelCase")]
pub enum Margin {
    /// CSS pixels.
    Px(f64),
    /// Multiples of the tallest text line of the anchor, or 16 pixels without one.
    Lines(f64),
}

/// Where an anchor lies on its slide.
#[derive(Debug, Clone, PartialEq, Serialize, Deserialize)]
pub struct SlideRect {
    pub slide: u32,
    /// The union of `rects`.
    pub bounds: Rect,
    /// The shape's frame, or one rectangle per text line of the range.
    pub rects: Vec<Rect>,
}

/// What to render and how much context to keep.
#[derive(Debug, Clone, PartialEq, Serialize, Deserialize)]
pub struct RenderAround {
    pub anchor: Anchor,
    pub margin: Margin,
    pub scale: f32,
    pub max_width: Option<u32>,
    pub max_height: Option<u32>,
}

/// A crop of one slide around the anchor.
#[derive(Debug, Clone, PartialEq)]
pub struct RenderedArea {
    pub png: Vec<u8>,
    /// The slide index.
    pub page: Option<u32>,
    /// The crop in slide CSS pixels, snapped to whole pixels of `scale`.
    pub bounds: Rect,
    /// The anchor's rectangles, in slide CSS pixels.
    pub anchor_bounds: Vec<Rect>,
    /// The scale the slide was rendered at: the request's, lowered to fit `max_width`/`max_height`.
    pub scale: f32,
    pub substitutions: Vec<FontSubstitution>,
    pub skipped_images: usize,
    pub unavailable_images: usize,
}

fn rect(bounds: [f32; 4]) -> Rect {
    Rect {
        x: f64::from(bounds[0]),
        y: f64::from(bounds[1]),
        width: f64::from(bounds[2]),
        height: f64::from(bounds[3]),
    }
}

fn union(rects: &[Rect]) -> Rect {
    let left = rects.iter().map(|r| r.x).fold(f64::INFINITY, f64::min);
    let top = rects.iter().map(|r| r.y).fold(f64::INFINITY, f64::min);
    let right = rects
        .iter()
        .map(|r| r.x + r.width)
        .fold(f64::NEG_INFINITY, f64::max);
    let bottom = rects
        .iter()
        .map(|r| r.y + r.height)
        .fold(f64::NEG_INFINITY, f64::max);
    Rect {
        x: left,
        y: top,
        width: right - left,
        height: bottom - top,
    }
}

fn refusal(message: &str) -> Error {
    Error::Raster(message.to_owned())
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

impl Presentation {
    fn slide_index(&self, slide_id: &str) -> Result<usize> {
        self.slide_ids()?
            .iter()
            .position(|id| id == slide_id)
            .ok_or_else(|| refusal(&format!("slide {slide_id} does not exist")))
    }

    fn locate_in(
        &self,
        rendered: &RenderedSlide,
        slide: usize,
        anchor: &Anchor,
    ) -> Result<SlideRect> {
        let rects: Vec<Rect> = match anchor {
            Anchor::Shape(target) => rendered
                .shape_bounds(&target.shape_id)
                .map(rect)
                .into_iter()
                .collect(),
            Anchor::Text(range) => {
                if range.start > range.end {
                    return Err(refusal("the text range ends before it starts"));
                }
                if !owns_story(&rendered.display_list.primitives, range) {
                    return Err(refusal("the story is not shown on the named shape"));
                }
                rendered
                    .story_bounds(&range.story_id, range.start, range.end)
                    .into_iter()
                    .map(rect)
                    .collect()
            }
        };
        if rects.is_empty() {
            return Err(refusal("the anchor is not shown on the slide"));
        }
        Ok(SlideRect {
            slide: slide as u32,
            bounds: union(&rects),
            rects,
        })
    }

    fn anchor_slide(&self, anchor: &Anchor) -> Result<usize> {
        match anchor {
            Anchor::Shape(target) => self.slide_index(&target.slide_id),
            Anchor::Text(range) => self.slide_index(&range.slide_id),
        }
    }

    /// Where `anchor` lies on its slide.
    pub fn locate(&self, anchor: &Anchor) -> Result<Vec<SlideRect>> {
        let slide = self.anchor_slide(anchor)?;
        let (rendered, _) = self.render_slide_with_renderer(slide, FontPolicy::default())?;
        Ok(vec![self.locate_in(&rendered, slide, anchor)?])
    }

    /// The slide cropped to the anchor plus `margin`, clamped to the slide, cut from the slide
    /// rendered at the effective scale.
    pub fn render_around(&self, request: &RenderAround) -> Result<RenderedArea> {
        let slide = self.anchor_slide(&request.anchor)?;
        let (rendered, fallback) = self.render_slide_with_renderer(slide, FontPolicy::default())?;
        let hit = self.locate_in(&rendered, slide, &request.anchor)?;
        let line = match request.anchor {
            Anchor::Text(_) => hit.rects.iter().map(|r| r.height).fold(0.0, f64::max),
            Anchor::Shape(_) => LINE_PX,
        };
        let (margin, unit) = match request.margin {
            Margin::Px(px) => (px, 1.0),
            Margin::Lines(lines) => (lines, line),
        };
        if !margin.is_finite() || margin < 0.0 {
            return Err(refusal("margin must be finite and nonnegative"));
        }
        let bounds = hit.bounds;
        let plan = ooxml_raster::plan_crop(
            [bounds.x, bounds.y, bounds.width, bounds.height],
            margin * unit,
            (
                f64::from(rendered.display_list.width),
                f64::from(rendered.display_list.height),
            ),
            request.scale,
            request.max_width,
            request.max_height,
            |scale| {
                let extent = |size: f32| (size * scale).ceil() as u32;
                (
                    extent(rendered.display_list.width),
                    extent(rendered.display_list.height),
                )
            },
        )
        .map_err(Error::Raster)?;
        let page = self.rasterize(
            &rendered,
            fallback.as_ref(),
            &RenderOptions {
                scale: plan.scale,
                ..RenderOptions::default()
            },
        )?;
        let png = ooxml_raster::crop_png(&page.bytes, plan.x, plan.y, plan.width, plan.height)
            .map_err(Error::Raster)?;
        let [x, y, width, height] = plan.bounds;
        Ok(RenderedArea {
            png,
            page: Some(slide as u32),
            bounds: Rect {
                x,
                y,
                width,
                height,
            },
            anchor_bounds: hit.rects,
            scale: plan.scale,
            substitutions: rendered.font_substitutions.clone(),
            skipped_images: page.skipped_images,
            unavailable_images: page.unavailable_images,
        })
    }
}
