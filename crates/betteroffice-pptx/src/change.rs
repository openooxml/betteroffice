//! A change to a presentation shown as before and after images.

use std::collections::BTreeMap;

use pptx_edit::{DeckSession, DocumentVersion, EditRequest};
use pptx_render::RenderedSlide;
use serde_json::Value;

pub use ooxml_raster::{CompareOptions, CompareView, Compared, PixelRect};

use crate::around::{LINE_PX, rect, refusal, union};
use crate::presentation::slide_scope;
use crate::{
    Anchor, Error, Margin, Presentation, Rect, RenderAround, RenderOptions, RenderedArea, Result,
    SlideRect,
};

/// A change to a presentation.
#[derive(Debug, Clone, PartialEq)]
pub enum ChangeRef {
    /// A pending proposal, by id.
    Proposal(String),
    /// A batch that has not been applied.
    Batch(EditRequest),
    /// Everything committed after a version; only the current version is known.
    Since(DocumentVersion),
}

fn slide_id(anchor: &Anchor) -> &str {
    match anchor {
        Anchor::Shape(target) => &target.slide_id,
        Anchor::Text(range) => &range.slide_id,
    }
}

fn index_in(session: &DeckSession, slide_id: &str) -> Result<usize> {
    session
        .slide_ids()?
        .iter()
        .position(|id| id == slide_id)
        .ok_or_else(|| {
            refusal(&format!(
                "slide {slide_id} is not in the deck after the change"
            ))
        })
}

type Boxes = BTreeMap<Option<String>, Vec<(String, Option<Rect>)>>;

fn strip_object_ids(value: &mut Value) {
    match value {
        Value::Object(map) => {
            map.remove("objectId");
            map.values_mut().for_each(strip_object_ids);
        }
        Value::Array(items) => items.iter_mut().for_each(strip_object_ids),
        _ => {}
    }
}

/// Each shape's primitives, and the shape ids in the order the slide paints them.
fn primitives(slide: &RenderedSlide) -> (Boxes, Vec<String>) {
    let mut by_shape = Boxes::new();
    let mut order = Vec::new();
    for primitive in &slide.display_list.primitives {
        let Ok(mut value) = serde_json::to_value(primitive) else {
            continue;
        };
        let shape = value["shapeId"].as_str().map(str::to_owned);
        let field = |name: &str| value[name].as_f64();
        let frame = match (field("x"), field("y"), field("w"), field("h")) {
            (Some(x), Some(y), Some(width), Some(height)) => Some(Rect {
                x,
                y,
                width,
                height,
            }),
            _ => None,
        };
        if let Some(id) = shape.as_ref().filter(|_| !by_shape.contains_key(&shape)) {
            order.push(id.clone());
        }
        strip_object_ids(&mut value);
        by_shape
            .entry(shape)
            .or_default()
            .push((value.to_string(), frame));
    }
    (by_shape, order)
}

fn covering(rects: impl IntoIterator<Item = Rect>) -> Option<Rect> {
    let rects: Vec<Rect> = rects.into_iter().collect();
    (!rects.is_empty()).then(|| union(&rects))
}

/// Shapes present in both states whose place in the paint order moved: those outside a
/// longest run that keeps its relative order.
fn reordered(before: &[String], after: &[String]) -> Vec<String> {
    let position: BTreeMap<&str, usize> = after
        .iter()
        .enumerate()
        .map(|(at, id)| (id.as_str(), at))
        .collect();
    let common: Vec<(&String, usize)> = before
        .iter()
        .filter_map(|id| position.get(id.as_str()).map(|at| (id, *at)))
        .collect();
    let mut tails: Vec<usize> = Vec::new();
    let mut parent = vec![None; common.len()];
    for (index, (_, at)) in common.iter().enumerate() {
        let slot = tails.partition_point(|&tail| common[tail].1 < *at);
        parent[index] = slot.checked_sub(1).map(|prev| tails[prev]);
        if slot == tails.len() {
            tails.push(index);
        } else {
            tails[slot] = index;
        }
    }
    let mut kept = vec![false; common.len()];
    let mut cursor = tails.last().copied();
    while let Some(index) = cursor {
        kept[index] = true;
        cursor = parent[index];
    }
    common
        .iter()
        .zip(kept)
        .filter(|(_, kept)| !kept)
        .map(|((id, _), _)| (*id).clone())
        .collect()
}

fn overlaps(a: &Rect, b: &Rect) -> bool {
    a.x < b.x + b.width && b.x < a.x + a.width && a.y < b.y + b.height && b.y < a.y + a.height
}

/// The slide areas whose painting differs: changed shapes, shapes moved over another in paint
/// order, unmatched unattached primitives, and the whole slide for a new background.
fn changed_areas(before: &RenderedSlide, after: &RenderedSlide) -> Vec<Rect> {
    let (width, height) = (after.display_list.width, after.display_list.height);
    if before.display_list.background != after.display_list.background {
        return vec![Rect {
            x: 0.0,
            y: 0.0,
            width: f64::from(width),
            height: f64::from(height),
        }];
    }
    let ((old, old_order), (new, order)) = (primitives(before), primitives(after));
    let mut areas = Vec::new();
    for shape in old
        .keys()
        .chain(new.keys().filter(|key| !old.contains_key(*key)))
    {
        let (left, right) = (old.get(shape), new.get(shape));
        let empty = Vec::new();
        let (left, right) = (left.unwrap_or(&empty), right.unwrap_or(&empty));
        match shape {
            Some(id) => {
                if left
                    .iter()
                    .map(|(text, _)| text)
                    .eq(right.iter().map(|(text, _)| text))
                {
                    continue;
                }
                let framed = [before.shape_bounds(id), after.shape_bounds(id)]
                    .into_iter()
                    .flatten()
                    .map(rect);
                let area = covering(framed)
                    .or_else(|| covering(left.iter().chain(right).filter_map(|(_, frame)| *frame)));
                areas.extend(area);
            }
            None => {
                let unmatched = |from: &[(String, Option<Rect>)],
                                 other: &[(String, Option<Rect>)]| {
                    let mut pool: Vec<&String> = other.iter().map(|(text, _)| text).collect();
                    from.iter()
                        .filter(
                            |(text, _)| match pool.iter().position(|known| *known == text) {
                                Some(at) => {
                                    pool.swap_remove(at);
                                    false
                                }
                                None => true,
                            },
                        )
                        .filter_map(|(_, frame)| *frame)
                        .collect::<Vec<_>>()
                };
                areas.extend(unmatched(left, right));
                areas.extend(unmatched(right, left));
            }
        }
    }
    let frame = |id: &str| {
        covering(
            [before.shape_bounds(id), after.shape_bounds(id)]
                .into_iter()
                .flatten()
                .map(rect),
        )
    };
    let moved = reordered(&old_order, &order);
    if !moved.is_empty() {
        let frames: Vec<(&String, Rect)> = order
            .iter()
            .filter_map(|id| frame(id).map(|area| (id, area)))
            .collect();
        for id in &moved {
            let Some(area) = frame(id) else { continue };
            if frames
                .iter()
                .any(|(other, at)| *other != id && overlaps(&area, at))
            {
                areas.push(area);
            }
        }
    }
    areas
}

impl Presentation {
    fn after_session(&self, change: &ChangeRef) -> Result<Option<DeckSession>> {
        match change {
            ChangeRef::Proposal(id) => Ok(Some(self.session.proposal_preview_session(id)?)),
            ChangeRef::Batch(request) => self
                .session
                .preview_edit_batch(request)?
                .map(Some)
                .map_err(|refusal| Error::ChangeRefused(Box::new(refusal))),
            ChangeRef::Since(version) if *version == self.session.version() => Ok(None),
            ChangeRef::Since(version) => Err(Error::UnsupportedChange(format!(
                "no state is kept for version {version}"
            ))),
        }
    }

    fn render_in(&self, session: &DeckSession, index: usize) -> Result<RenderedSlide> {
        let scope = slide_scope(session, index)?;
        #[cfg(feature = "fonts")]
        self.prepare_fonts(session.package(), std::slice::from_ref(&scope))?;
        let rendered = self
            .renderer()
            .layout_scoped_slide(session.package(), &scope)?;
        self.with_fonts(rendered)
    }

    /// The slide of `around` as it is and as `change` would leave it, in one image cut around
    /// the anchor as [`Presentation::render_around`] cuts it. The crop covers the anchor in both
    /// states; the area's `anchor_bounds` are those of the state after, or before when the
    /// anchor is gone. `Highlight` outlines the shapes whose painting differs. The views come
    /// with the default [`CompareOptions`].
    pub fn render_change(
        &self,
        change: ChangeRef,
        around: &RenderAround,
        view: CompareView,
    ) -> Result<RenderedArea> {
        self.render_change_with(change, around, view, &CompareOptions::default())
    }

    /// [`Presentation::render_change`] with `options` for the captions, frames and outlines. The
    /// area's `compared` gives the rectangle of each half in `png`.
    pub fn render_change_with(
        &self,
        change: ChangeRef,
        around: &RenderAround,
        view: CompareView,
        options: &CompareOptions,
    ) -> Result<RenderedArea> {
        let preview = self.after_session(&change)?;
        let id = slide_id(&around.anchor);
        let before_index = self.slide_index(id)?;
        let before = self.render_slide(before_index)?;
        let (after_index, after) = match &preview {
            Some(session) => {
                let index = index_in(session, id)?;
                (index, self.render_in(session, index)?)
            }
            None => (before_index, self.render_slide(before_index)?),
        };
        let hits: Vec<SlideRect> = [(&before, before_index), (&after, after_index)]
            .into_iter()
            .filter_map(|(slide, index)| self.locate_in(slide, index, &around.anchor).ok())
            .collect();
        let Some(last) = hits.last() else {
            return Err(refusal(
                "the anchor is shown neither before nor after the change",
            ));
        };
        let bounds = union(&hits.iter().map(|hit| hit.bounds).collect::<Vec<_>>());
        let line = match around.anchor {
            Anchor::Text(_) => hits
                .iter()
                .flat_map(|hit| &hit.rects)
                .map(|r| r.height)
                .fold(0.0, f64::max),
            Anchor::Shape(_) => LINE_PX,
        };
        let margin = match around.margin {
            Margin::Px(px) => px,
            Margin::Lines(lines) => lines * line,
        }
        .max(0.0);
        let (page_width, page_height) = (
            f64::from(before.display_list.width),
            f64::from(before.display_list.height),
        );
        let plan = ooxml_raster::plan_crop(
            [
                bounds.x - margin,
                bounds.y - margin,
                bounds.width + 2.0 * margin,
                bounds.height + 2.0 * margin,
            ],
            (page_width, page_height),
            around.scale,
            around.max_width,
            around.max_height,
            |scale| {
                let extent = |size: f32| (size * scale).ceil() as u32;
                (
                    extent(before.display_list.width),
                    extent(before.display_list.height),
                )
            },
        )
        .map_err(Error::Raster)?;
        let render_options = RenderOptions {
            scale: plan.scale,
            ..RenderOptions::default()
        };
        let cut = |session: &DeckSession, slide: &RenderedSlide| -> Result<_> {
            let page = self.rasterize_in(session, slide, &render_options)?;
            let png = ooxml_raster::crop_png(&page.bytes, plan.x, plan.y, plan.width, plan.height)
                .map_err(Error::Raster)?;
            Ok((png, page))
        };
        let (before_png, _) = cut(&self.session, &before)?;
        let (after_png, after_page) = cut(preview.as_ref().unwrap_or(&self.session), &after)?;
        let [x, y, ..] = plan.bounds;
        let scale = f64::from(plan.scale);
        let (crop_width, crop_height) = (f64::from(plan.width), f64::from(plan.height));
        let outlined = matches!(view, CompareView::Highlight) || options.changes;
        let pixels: Vec<[u32; 4]> = if outlined {
            changed_areas(&before, &after)
                .iter()
                .filter_map(|area| {
                    let left = ((area.x - x) * scale).floor().max(0.0);
                    let top = ((area.y - y) * scale).floor().max(0.0);
                    let right = ((area.x + area.width - x) * scale).ceil().min(crop_width);
                    let bottom = ((area.y + area.height - y) * scale).ceil().min(crop_height);
                    (right > left && bottom > top).then_some([
                        left as u32,
                        top as u32,
                        (right - left) as u32,
                        (bottom - top) as u32,
                    ])
                })
                .collect()
        } else {
            Vec::new()
        };
        let (png, compared) =
            ooxml_raster::compose_view(&before_png, &after_png, view, &pixels, plan.scale, options)
                .map_err(Error::Raster)?;
        let [x, y, width, height] = plan.bounds;
        let anchor_bounds = last.rects.clone();
        Ok(RenderedArea {
            png,
            page: Some(after_index as u32),
            bounds: Rect {
                x,
                y,
                width,
                height,
            },
            anchor_bounds,
            scale: plan.scale,
            substitutions: after.font_substitutions.clone(),
            skipped_images: after_page.skipped_images,
            unavailable_images: after_page.unavailable_images,
            compared: Some(compared),
        })
    }
}
