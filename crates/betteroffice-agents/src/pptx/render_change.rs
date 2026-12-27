use std::cell::{Cell, RefCell};

use betteroffice_pptx::{Error, RenderedPng, RenderedSlide, ShapeTarget, TextRange};

use super::render_around::{anchor_slide, locate_in, paint_area, plan};
use super::{Anchor, PptxAgentPresentation};
use crate::render::union;
use crate::render_change::{compose, follow_range};
use crate::{
    DocumentToolError, PageRect, RenderAround, RenderChange, RenderedArea, RenderedChange, Result,
};

struct State<'a> {
    rendered: &'a RenderedSlide,
    paint: &'a dyn Fn(f32) -> betteroffice_pptx::Result<RenderedPng>,
    slide: usize,
    slides: u32,
}

impl PptxAgentPresentation {
    /// Shows an area of a slide before and after accepting a pending proposal. The area covers the
    /// anchor in both states. A range follows its words; where the edit leaves that in doubt, it
    /// grows to the whole text.
    pub fn render_change(
        &self,
        request: &RenderChange<RenderAround<Anchor>>,
    ) -> Result<RenderedChange<RenderedArea>> {
        let current = self.review(&request.proposal)?.fresh()?;
        let held = self.proposals.get(&request.proposal)?;
        let proposal = &held.data;
        let deck = &self.presentation;
        let anchor = &request.around.anchor;
        let (slide_id, shape_id) = match anchor {
            Anchor::Shape(target) => (&target.slide_id, &target.shape_id),
            Anchor::Text(range) => (&range.slide_id, &range.shape_id),
        };
        for (first, now) in held.value.changes.iter().zip(&current.changes) {
            if moved_from(&first.reference, &now.reference, shape_id)
                || moved_from(&first.slide_id, &now.slide_id, slide_id)
            {
                return Err(DocumentToolError::new(
                    "STALE_TARGET",
                    "This id has named another new shape or slide since the proposal was made. Discard the proposal and propose it again.",
                ));
            }
        }
        let ids = deck.slide_ids()?;
        let slides = ids.len() as u32;
        let with_after = |before: Option<State<'_>>| {
            let slides = Cell::new(0);
            let anchors = RefCell::new([anchor.clone(), anchor.clone()]);
            deck.with_proposed_slide(
                proposal,
                |session| {
                    let ids = session.slide_ids().map_err(Error::from)?;
                    slides.set(ids.len() as u32);
                    if let Anchor::Text(range) = anchor
                        && let Ok(old) = deck.story(&range.story_id)
                        && let Ok(new) = session.story(&range.story_id)
                    {
                        let (old, new) = (old.plain_text(), new.plain_text());
                        let texts = [old.as_str(), new.as_str()];
                        let states = follow_range(texts, texts, true, [range.start, range.end]);
                        anchors.replace(states.map(|[start, end]| {
                            Anchor::Text(TextRange {
                                start,
                                end,
                                ..range.clone()
                            })
                        }));
                    }
                    Ok(ids.iter().position(|id| id == slide_id))
                },
                |after| {
                    let after = after.map(|(slide, rendered, paint)| State {
                        rendered,
                        paint,
                        slide,
                        slides: slides.get(),
                    });
                    show(request, before, after, &anchors.borrow())
                },
            )
        };
        if !ids.contains(slide_id) {
            return with_after(None);
        }
        let (slide, _) = anchor_slide(deck, anchor)?;
        deck.with_rendered_slide(slide, |rendered, paint| {
            with_after(Some(State {
                rendered,
                paint,
                slide,
                slides,
            }))
        })
    }
}

/// Whether a new shape or slide, first called `first` and now `now`, can have been called `id`
/// before. New ids end in a number that counts up, and another one that is accepted takes the next.
fn moved_from(first: &str, now: &str, id: &str) -> bool {
    match (split_id(first), split_id(now), split_id(id)) {
        (Some((kind, first)), Some((_, now)), Some((own, id))) => {
            kind == own && (first..now).contains(&id)
        }
        _ => false,
    }
}

fn split_id(id: &str) -> Option<(&str, u64)> {
    let (kind, number) = id.rsplit_once(':')?;
    Some((kind, number.parse().ok()?))
}

fn show(
    request: &RenderChange<RenderAround<Anchor>>,
    before: Option<State<'_>>,
    after: Option<State<'_>>,
    [anchor, changed]: &[Anchor; 2],
) -> Result<RenderedChange<RenderedArea>> {
    let around = &request.around;
    let locate = |state: &State<'_>, anchor: &Anchor| {
        match locate_in(state.rendered, state.slide, anchor) {
            // Not in this state; the other one may still show it.
            Err(error) if error.code.starts_with("UNKNOWN_") => Ok(Err(error)),
            found => found.map(Ok),
        }
    };
    let old = before
        .as_ref()
        .map(|state| locate(state, anchor))
        .transpose()?;
    let new = after
        .as_ref()
        .map(|state| match (locate(state, changed), changed) {
            // The change can leave the range pointing at nothing; its shape is still there.
            (Err(_) | Ok(Err(_)), Anchor::Text(range)) if matches!(old, Some(Ok(_))) => {
                let shape = ShapeTarget {
                    slide_id: range.slide_id.clone(),
                    shape_id: range.shape_id.clone(),
                };
                locate(state, &Anchor::Shape(shape))
            }
            (found, _) => found,
        })
        .transpose()?;
    let (old, new) = match (old, new) {
        (Some(Err(error)), None | Some(Err(_))) | (None, Some(Err(error))) => return Err(error),
        (None, None) => {
            return Err(DocumentToolError::new(
                "UNKNOWN_SLIDE",
                "the anchor's slide does not exist",
            ));
        }
        (old, new) => (old.and_then(Result::ok), new.and_then(Result::ok)),
    };
    let bounds: Vec<_> = [&old, &new]
        .into_iter()
        .flatten()
        .map(|hit| hit.bounds)
        .collect();
    let rects = |hit: Option<PageRect>| hit.map_or_else(Vec::new, |hit| hit.rects);
    let (old, new) = (rects(old), rects(new));
    let whole = PageRect {
        page: 0,
        bounds: union(&bounds),
        rects: [&old[..], &new].concat(),
    };
    let area = |state: Option<State<'_>>, rects| {
        state
            .map(|state| {
                let plan = plan(around, state.rendered, &whole)?;
                let hit = PageRect {
                    page: state.slide as u32 + 1,
                    bounds: whole.bounds,
                    rects,
                };
                paint_area(state.paint, plan, hit, state.slides)
            })
            .transpose()
    };
    compose(area(before, old)?, area(after, new)?, request.view)
}
