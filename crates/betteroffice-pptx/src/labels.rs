//! Labelled renders: the regions of a slide, the ids drawn on them, and hit testing a pixel.

use std::collections::HashMap;
use std::sync::Arc;

use ooxml_raster::{LabelStyle, smallest_at, word_span};
use pptx_edit::ReadRequest;
use pptx_render::{HitTestResult, RenderedSlide};
use serde::{Deserialize, Serialize};

use crate::{Anchor, Error, Presentation, Result, ShapeTarget, TextRange};

pub use ooxml_raster::Bounds;

/// A labelled element of a rendered slide, bounds in image pixels.
pub type Region = ooxml_raster::Region<Anchor>;

/// What the regions and labels of a render stand for.
#[derive(Debug, Clone, Copy, PartialEq, Eq, Default, Serialize, Deserialize)]
#[serde(rename_all = "camelCase")]
pub enum LabelLevel {
    /// One region per shape, labelled `s1`, `s2` and on in paint order.
    #[default]
    Shape,
    /// One region per non-empty paragraph, labelled `p1`, `p2` and on in reading order.
    Paragraph,
}

/// Draws a label on each region of the render.
#[derive(Debug, Clone, Copy, PartialEq, Eq, Default, Serialize, Deserialize)]
#[serde(rename_all = "camelCase")]
pub struct LabelOptions {
    pub level: LabelLevel,
    pub style: LabelStyle,
}

#[derive(Clone)]
pub(crate) struct Hit {
    level: LabelLevel,
    slide_id: String,
    layout: Arc<RenderedSlide>,
    texts: HashMap<String, String>,
}

impl std::fmt::Debug for Hit {
    fn fmt(&self, formatter: &mut std::fmt::Formatter<'_>) -> std::fmt::Result {
        formatter
            .debug_struct("Hit")
            .field("level", &self.level)
            .field("slide_id", &self.slide_id)
            .finish_non_exhaustive()
    }
}

fn bounds(frame: [f32; 4], scale: f32) -> Bounds {
    Bounds {
        x: frame[0],
        y: frame[1],
        width: frame[2],
        height: frame[3],
    }
    .scaled(scale)
}

fn collect_ids(shapes: &[pptx_edit::ShapeSnapshot], ids: &mut Vec<String>) {
    for shape in shapes {
        ids.push(shape.id.clone());
        collect_ids(&shape.children, ids);
    }
}

impl Hit {
    pub(crate) fn new(
        presentation: &Presentation,
        layout: RenderedSlide,
        slide_id: &str,
        level: LabelLevel,
        scale: f32,
    ) -> Result<(Self, Vec<Region>)> {
        let read = presentation
            .read_content(&ReadRequest {
                slide_ids: Some(vec![slide_id.to_owned()]),
            })?
            .map_err(|refusal| Error::Raster(refusal.failure.message))?;
        let mut regions = Vec::new();
        let mut texts = HashMap::new();
        match level {
            LabelLevel::Shape => {
                let mut ids = Vec::new();
                for slide in &read.slides {
                    collect_ids(&slide.shapes, &mut ids);
                }
                for id in ids {
                    if let Some(frame) = layout.shape_bounds(&id) {
                        regions.push(Region {
                            label: format!("s{}", regions.len() + 1),
                            anchor: Anchor::Shape(ShapeTarget {
                                slide_id: slide_id.to_owned(),
                                shape_id: id,
                            }),
                            bounds: bounds(frame, scale),
                        });
                    }
                }
            }
            LabelLevel::Paragraph => {
                for story in read.stories {
                    for paragraph in &story.paragraphs {
                        if paragraph.start == paragraph.end {
                            continue;
                        }
                        let frames =
                            layout.story_bounds(&story.story_id, paragraph.start, paragraph.end);
                        let Some(frame) = frames
                            .iter()
                            .map(|frame| bounds(*frame, scale))
                            .reduce(|known, frame| known.union(&frame))
                        else {
                            continue;
                        };
                        regions.push(Region {
                            label: format!("p{}", regions.len() + 1),
                            anchor: Anchor::Text(TextRange {
                                slide_id: slide_id.to_owned(),
                                shape_id: story.shape_id.clone(),
                                story_id: story.story_id.clone(),
                                start: paragraph.start,
                                end: paragraph.end,
                            }),
                            bounds: frame,
                        });
                    }
                    texts.insert(story.story_id, story.text);
                }
            }
        }
        let hit = Self {
            level,
            slide_id: slide_id.to_owned(),
            layout: Arc::new(layout),
            texts,
        };
        Ok((hit, regions))
    }

    pub(crate) fn at(&self, regions: &[Region], scale: f32, x: f32, y: f32) -> Option<Anchor> {
        match self.level {
            LabelLevel::Shape => smallest_at(regions, x, y).map(|region| region.anchor.clone()),
            LabelLevel::Paragraph => match self.layout.hit_test(x / scale, y / scale)? {
                HitTestResult::Shape { shape_id } => Some(Anchor::Shape(ShapeTarget {
                    slide_id: self.slide_id.clone(),
                    shape_id,
                })),
                HitTestResult::Text {
                    shape_id,
                    story_id,
                    position,
                } => {
                    let (start, end) = match self.texts.get(&story_id) {
                        Some(text) => word_span(text, position),
                        None => (position, position),
                    };
                    Some(Anchor::Text(TextRange {
                        slide_id: self.slide_id.clone(),
                        shape_id,
                        story_id,
                        start,
                        end,
                    }))
                }
            },
        }
    }
}
