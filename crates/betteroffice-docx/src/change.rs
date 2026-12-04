//! A change to a document shown as before and after images.

use std::collections::BTreeSet;

use docx_edit::structured::Anchor;
use docx_edit::{DocumentVersion, EditRequest, EngineSession, UndoSession};

pub use ooxml_raster::{CompareOptions, CompareView, Compared, PixelRect};

use crate::around::{Found, PageRect, union};
use crate::{Document, Error, Rect, RenderAround, RenderedArea, Result};

/// A change to a document.
#[derive(Debug, Clone, PartialEq, Eq)]
pub enum ChangeRef {
    /// Not available for documents yet.
    Proposal(String),
    /// A batch that has not been applied. Its `expect_version` is replaced by the version of the
    /// document as opened, as a document keeps none of its own.
    Batch(EditRequest),
    /// Not available for documents yet.
    Since(DocumentVersion),
}

fn apply_batch(request: &EditRequest, engine: &EngineSession) -> Result<()> {
    let mut request = request.clone();
    request.expect_version = engine.doc().version();
    match engine.doc().apply_edits(&request, &UndoSession::new()) {
        Ok(Ok(_)) => Ok(()),
        Ok(Err(refusal)) => Err(Error::ChangeRefused(Box::new(refusal))),
        Err(error) => Err(error.into()),
    }
}

fn found(
    document: &Document,
    anchor: &Anchor,
    prepare: &dyn Fn(&EngineSession) -> Result<()>,
) -> Result<Option<Found>> {
    match document.through_engine(anchor, true, prepare, Ok) {
        Ok(found) => Ok(Some(found)),
        Err(Error::ParagraphNotFound(_)) => Ok(None),
        Err(error) => Err(error),
    }
}

fn on_page(
    found: &Option<Found>,
    page: u32,
) -> Option<(
    &PageRect,
    (f64, f64),
    usize,
    &docx_layout::display_list::DisplayList,
)> {
    let found = found.as_ref()?;
    found
        .hits
        .iter()
        .zip(&found.lists)
        .find(|((hit, _), _)| hit.page == page)
        .map(|((hit, size), (ordinal, list))| (hit, *size, *ordinal, list))
}

impl Document {
    /// One image per page the anchor of `around` lies on before or after the batch, each the
    /// crop of that page as it is beside the crop after the batch. A crop covers the anchor in
    /// both states; a page the anchor is not on in one of them shows blank on that side.
    /// `Highlight` outlines what differs between the two crops. `Proposal` and `Since` are not
    /// supported for documents. The views come with the default [`CompareOptions`].
    pub fn render_change(
        &self,
        change: ChangeRef,
        around: &RenderAround,
        view: CompareView,
    ) -> Result<Vec<RenderedArea>> {
        self.render_change_with(change, around, view, &CompareOptions::default())
    }

    /// [`Document::render_change`] with `options` for the captions, frames and outlines. Each
    /// area's `compared` gives the rectangle of each half in `png`.
    pub fn render_change_with(
        &self,
        change: ChangeRef,
        around: &RenderAround,
        view: CompareView,
        options: &CompareOptions,
    ) -> Result<Vec<RenderedArea>> {
        let request = match change {
            ChangeRef::Batch(request) => request,
            ChangeRef::Proposal(_) => {
                return Err(Error::UnsupportedChange(
                    "a document keeps no proposals to render".to_owned(),
                ));
            }
            ChangeRef::Since(_) => {
                return Err(Error::UnsupportedChange(
                    "a document keeps no version to go back to".to_owned(),
                ));
            }
        };
        if !around.scale.is_finite() || around.scale <= 0.0 {
            return Err(Error::Render("scale must be finite and positive".into()));
        }
        let before = found(self, &around.anchor, &|_| Ok(()))?;
        let after = found(self, &around.anchor, &|engine| {
            apply_batch(&request, engine)
        })?;
        let pages: BTreeSet<u32> = [&before, &after]
            .into_iter()
            .flatten()
            .flat_map(|found| found.hits.iter().map(|(hit, _)| hit.page))
            .collect();
        if pages.is_empty() {
            return Err(Error::ParagraphNotFound(
                "the anchor is placed neither before nor after the change".to_owned(),
            ));
        }
        let mut areas = Vec::with_capacity(pages.len());
        for page in pages {
            let sides = [on_page(&before, page), on_page(&after, page)];
            let hits: Vec<Rect> = sides.iter().flatten().map(|side| side.0.bounds).collect();
            let present = sides[1].or(sides[0]).expect("the page has a side");
            let hit = PageRect {
                page,
                bounds: union(&hits),
                rects: present.0.rects.clone(),
            };
            let crops = sides
                .iter()
                .map(|side| {
                    side.map(|(_, size, ordinal, list)| {
                        self.crop_page(around, &hit, size, ordinal, list)
                    })
                    .transpose()
                })
                .collect::<Result<Vec<_>>>()?;
            let [before_area, after_area] = [&crops[0], &crops[1]];
            let template = after_area
                .as_ref()
                .or(before_area.as_ref())
                .expect("a crop");
            let blank = || -> Result<Vec<u8>> {
                let (width, height) = ooxml_raster::png_size(&template.png)
                    .ok_or_else(|| Error::Render("a crop is not a PNG".to_owned()))?;
                ooxml_raster::blank_png(width, height).map_err(Error::Render)
            };
            let before_png = match before_area {
                Some(area) => area.png.clone(),
                None => blank()?,
            };
            let after_png = match after_area {
                Some(area) => area.png.clone(),
                None => blank()?,
            };
            let (width, height) = ooxml_raster::png_size(&after_png)
                .ok_or_else(|| Error::Render("a crop is not a PNG".to_owned()))?;
            let changed = if !(matches!(view, CompareView::Highlight) || options.changes) {
                Ok(Vec::new())
            } else if before_area.is_some() && after_area.is_some() {
                ooxml_raster::changed_areas(&before_png, &after_png)
            } else {
                Ok(vec![[0, 0, width, height]])
            };
            let (png, compared) = changed
                .and_then(|areas| {
                    ooxml_raster::compose_view(
                        &before_png,
                        &after_png,
                        view,
                        &areas,
                        template.scale,
                        options,
                    )
                })
                .map_err(Error::Render)?;
            areas.push(RenderedArea {
                png,
                compared: Some(compared),
                ..template.clone()
            });
        }
        Ok(areas)
    }
}
