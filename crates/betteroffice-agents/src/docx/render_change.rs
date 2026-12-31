use betteroffice_docx::{Document, ParagraphTarget, RenderLayout, RenderedPage};
use docx_edit::SegmentContent;
use docx_layout::display_list::DisplayList;

use super::reading::session;
use super::render_around::{Found, find, page_plan, shown, shown_text, surface, warnings};
use super::{Anchor, DocxAgentDocument};
use crate::render::union;
use crate::render_change::{compose, follow_range};
use crate::{PageRect, RenderAround, RenderChange, RenderedArea, RenderedChange, Result};

type Paint<'a> = &'a dyn Fn(&DisplayList, usize, f32) -> betteroffice_docx::Result<RenderedPage>;

impl DocxAgentDocument {
    /// Shows an anchor before and after accepting a pending proposal, one image for each page it is
    /// on in either state. Where it stays on a page, both states show the same part of that page.
    /// A range follows its words; where the edit leaves that in doubt, it grows to the paragraph.
    pub fn render_change(
        &self,
        request: &RenderChange<RenderAround<Anchor>>,
    ) -> Result<Vec<RenderedChange<RenderedArea>>> {
        let proposed = self
            .preview(Some(&request.proposal))?
            .expect("a proposal has a preview");
        let anchor = &request.around.anchor;
        let [anchor, changed] = &follow_anchor(&self.document, &proposed, anchor)?;
        self.document.with_render_layout(
            |layout| keep(find(&self.document, layout, anchor)),
            |before, paint_before| {
                proposed.with_render_layout(
                    |layout| keep(find_changed(&proposed, layout, changed)),
                    |after, paint_after| {
                        let states = match (before, after) {
                            (Err(error), Err(_)) => return Err(error),
                            (before, after) => {
                                [(before.ok(), paint_before), (after.ok(), paint_after)]
                            }
                        };
                        show(request, &states)
                    },
                )
            },
        )
    }
}

/// Keeps the refusal of a state that does not hold the anchor; the other state may.
fn keep(found: Result<Option<Found>>) -> Result<Option<Result<Found>>> {
    match found {
        Err(error) if error.code == "UNKNOWN_REF" => Ok(Some(Err(error))),
        found => Ok(found?.map(Ok)),
    }
}

/// The anchor before and after the change, a range by the words it holds.
fn follow_anchor(document: &Document, changed: &Document, anchor: &Anchor) -> Result<[Anchor; 2]> {
    let same = || [anchor.clone(), anchor.clone()];
    let Anchor::Range(range) = anchor else {
        return Ok(same());
    };
    let ids = [&range.start.para_id, &range.end.para_id];
    let texts = |document: &Document| {
        session(document, |doc, model_id| {
            let Ok(units) = doc.story_segment_units(&range.story) else {
                return Ok([None, None]);
            };
            Ok(ids.map(|id| {
                units.iter().find_map(|unit| {
                    let (last, contents) = unit.split_last()?;
                    let SegmentContent::Pilcrow(mark) = &last.content else {
                        return None;
                    };
                    let own = model_id(&range.story, &mark.para_id) == *id;
                    own.then(|| shown_text(&shown(contents, range.view, 0)))
                })
            }))
        })
    };
    let [Some(first), Some(last)] = texts(document)? else {
        return Ok(same());
    };
    let [Some(new_first), Some(new_last)] = texts(changed)? else {
        return Ok(same());
    };
    let states = follow_range(
        [&first, &new_first],
        [&last, &new_last],
        ids[0] == ids[1],
        [range.start.offset, range.end.offset],
    );
    Ok(states.map(|[start, end]| {
        let mut range = range.clone();
        (range.start.offset, range.end.offset) = (start, end);
        Anchor::Range(range)
    }))
}

/// The change can leave a range pointing at nothing; its paragraph is still there.
fn find_changed(
    document: &Document,
    layout: &RenderLayout<'_>,
    anchor: &Anchor,
) -> Result<Option<Found>> {
    match (find(document, layout, anchor), anchor) {
        (Err(error), Anchor::Range(range)) if error.code == "INVALID_RANGE" => {
            let whole = ParagraphTarget {
                story: range.story.clone(),
                para_id: range.start.para_id.clone(),
            };
            find(document, layout, &Anchor::Paragraph(whole))
        }
        (found, _) => found,
    }
}

fn show(
    request: &RenderChange<RenderAround<Anchor>>,
    states: &[(Option<Found>, Paint<'_>); 2],
) -> Result<Vec<RenderedChange<RenderedArea>>> {
    let found = states.each_ref().map(|(found, _)| found.as_ref());
    let hits = found.map(|found| found.map(|found| found.hits.as_slice()).unwrap_or_default());
    let pages = hits.map(|hits| hits.iter().map(|(hit, _)| hit.page).collect::<Vec<_>>());
    let mut changes = Vec::new();
    for [old, new] in pair_pages([&pages[0], &pages[1]]) {
        let hits = [old.map(|at| &hits[0][at]), new.map(|at| &hits[1][at])];
        let whole = match hits {
            [Some((old, size)), Some((new, new_size))]
                if old.page == new.page && size == new_size =>
            {
                Some(PageRect {
                    page: old.page,
                    bounds: union(&[old.bounds, new.bounds]),
                    rects: [&old.rects[..], &new.rects].concat(),
                })
            }
            _ => None,
        };
        let plan = |state: usize, around: &RenderAround<Anchor>| {
            let (Some(found), Some((hit, size))) = (found[state], hits[state]) else {
                return Ok(None);
            };
            let page = surface(&found.display, hit.page as usize - 1)?;
            page_plan(around, whole.as_ref().unwrap_or(hit), *size, page).map(Some)
        };
        // At two scales the same text would look changed.
        let mut around = request.around.clone();
        for state in [0, 1] {
            if let Some(plan) = plan(state, &request.around)? {
                around.scale = around.scale.min(plan.scale);
            }
        }
        let area = |state: usize| -> Result<Option<RenderedArea>> {
            let (Some(plan), Some(found), Some((hit, _))) =
                (plan(state, &around)?, found[state], hits[state])
            else {
                return Ok(None);
            };
            let page = states[state].1(&found.display, hit.page as usize - 1, plan.scale)?;
            let warnings = warnings(&page);
            RenderedArea::from_page(&page.bytes, hit.clone(), found.page_count, plan, warnings)
                .map(Some)
        };
        changes.push(compose(area(0)?, area(1)?, request.view)?);
    }
    Ok(changes)
}

/// Which page before belongs to which page after, as places in the two lists. The same number of
/// pages is the same parts of the anchor, moved on or not. Otherwise pages go by their numbers.
fn pair_pages(pages: [&[u32]; 2]) -> Vec<[Option<usize>; 2]> {
    let [old, new] = pages;
    if old.len() == new.len() || !old.iter().any(|page| new.contains(page)) {
        let place = |at: usize| pages.map(|pages| (at < pages.len()).then_some(at));
        return (0..old.len().max(new.len())).map(place).collect();
    }
    let mut all = pages.concat();
    all.sort_unstable();
    all.dedup();
    let place = |page: u32| pages.map(|pages| pages.iter().position(|at| *at == page));
    all.into_iter().map(place).collect()
}

#[cfg(test)]
mod tests {
    use super::pair_pages;

    #[test]
    fn pages_that_show_the_same_part_are_paired() {
        let (first, second) = (Some(0), Some(1));
        assert_eq!(pair_pages([&[2], &[3]]), [[first, first]]);
        assert_eq!(
            pair_pages([&[2, 3], &[3, 4]]),
            [[first, first], [second, second]]
        );
        assert_eq!(
            pair_pages([&[2, 3], &[3]]),
            [[first, None], [second, first]]
        );
        assert_eq!(
            pair_pages([&[3], &[2, 3]]),
            [[None, first], [first, second]]
        );
        assert_eq!(
            pair_pages([&[1], &[2, 3]]),
            [[first, first], [None, second]]
        );
        assert_eq!(pair_pages([&[], &[7]]), [[None, first]]);
    }
}
