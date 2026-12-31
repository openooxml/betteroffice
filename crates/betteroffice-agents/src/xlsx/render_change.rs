use betteroffice_xlsx::{Error, GridGeometry, RenderOptions};

use super::render_around::{hidden, range_rect, scale_to_fit, widen};
use super::{RenderAround, RenderedArea, XlsxAgentWorkbook, corners};
use crate::render_change::{Area, compose};
use crate::{DocumentToolError, Rect, RenderChange, RenderedChange, Result};

impl Area for RenderedArea {
    fn image(&self) -> (&[u8], Rect, f32) {
        (&self.png, self.bounds, self.scale)
    }

    fn anchor(&self) -> &[Rect] {
        &self.anchor_bounds
    }
}

impl XlsxAgentWorkbook {
    /// Shows a range before and after accepting a pending proposal. The scale is lowered until the
    /// range and its whole margin fit the caps.
    pub fn render_change(
        &self,
        request: &RenderChange<RenderAround>,
    ) -> Result<RenderedChange<RenderedArea>> {
        self.review(&request.proposal)?.fresh()?;
        let proposal = &self.proposals.get(&request.proposal)?.data;
        let around = &request.around;
        let (sheet, id) = self.catalog().resolve(&around.anchor.sheet)?;
        self.refuse_frozen_panes(sheet)?;
        if !around.scale.is_finite() || around.scale <= 0.0 {
            return Err(Error::InvalidScale(around.scale).into());
        }
        if around.max_width == Some(0) || around.max_height == Some(0) {
            return Err(Error::InvalidViewport.into());
        }
        let anchor = corners(&around.anchor.range)?;
        let range = widen(anchor, around.margin);
        let book = &self.workbook;
        let old = GridGeometry::new(book.sheet(sheet)?, &book.model().styles);
        let mut options = RenderOptions {
            range: Some(range),
            scale: around.scale,
            ..RenderOptions::default()
        };
        let mut new = None;
        // The change can make a row taller, and both states are shown at one scale.
        let after = book.render_planned_proposal::<DocumentToolError>(
            &proposal.engine,
            sheet,
            proposal.options,
            |geometry| {
                for geometry in [&old, geometry] {
                    let bounds = range_rect(geometry, range);
                    if bounds.width <= 0.0 || bounds.height <= 0.0 {
                        return Err(hidden());
                    }
                    let scale = options.scale;
                    let scale = scale_to_fit(scale, bounds.width as f32, around.max_width);
                    options.scale = scale_to_fit(scale, bounds.height as f32, around.max_height);
                }
                new = Some(geometry.clone());
                Ok(options.clone())
            },
        )?;
        let new = new.expect("a rendered proposal has a geometry");
        let before = book.render_sheet(sheet, &options)?;
        let area = |rendered, geometry| {
            self.area(rendered, id.clone(), geometry, range, anchor, options.scale)
        };
        compose(
            Some(area(before, &old)),
            Some(area(after, &new)),
            request.view,
        )
    }
}
