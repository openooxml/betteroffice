//! A change to a workbook shown as before and after images.

use ooxml_raster::{CompareOptions, CompareView};
use xlsx_model::{CellRange, CellRef, SheetId};
use xlsx_render::region::viewport_for_range_with_geometry;

use super::batch::{DocumentVersion, EditRequest};
use super::{Workbook, current_cell_state, display_text_at};
use crate::{CalculationOptions, Error, RenderAround, RenderedArea, Result};

/// A change to a workbook.
#[derive(Debug, Clone, PartialEq)]
pub enum ChangeRef {
    /// A pending proposal, by id, as accepting it without force would apply it.
    Proposal(String),
    /// A batch that has not been applied.
    Batch(EditRequest),
    /// Everything committed after a version; only the current version is known.
    Since(DocumentVersion),
}

impl Workbook {
    fn replica(&self) -> Result<Workbook> {
        let mut replica = Workbook::open(&self.save()?)?;
        #[cfg(feature = "fonts")]
        {
            replica.font_manager = self.font_manager.clone();
            self.copy_fonts_to(&mut replica)?;
        }
        replica.rand_seed = self.rand_seed;
        replica.version_nonce = self.version_nonce.clone();
        replica.committed_changes = self.committed_changes;
        replica.proposals = self.proposals.clone();
        Ok(replica)
    }

    fn after_workbook(&self, change: &ChangeRef) -> Result<Option<Workbook>> {
        let mut after = match change {
            ChangeRef::Since(version) if *version == self.version() => return Ok(None),
            ChangeRef::Since(version) => {
                return Err(Error::UnsupportedChange(format!(
                    "no state is kept for version {version}"
                )));
            }
            _ => self.replica()?,
        };
        match change {
            ChangeRef::Proposal(id) => {
                after.accept_proposal(id, false, CalculationOptions::default())?;
            }
            ChangeRef::Batch(request) => {
                after
                    .apply_edits(request)?
                    .map_err(|refusal| Error::ChangeRefused(Box::new(refusal)))?;
            }
            ChangeRef::Since(_) => {}
        }
        Ok(Some(after))
    }

    fn cell_changed(&self, after: &Workbook, sheet: SheetId, at: CellRef) -> bool {
        current_cell_state(&self.model, sheet, at) != current_cell_state(&after.model, sheet, at)
            || display_text_at(&self.model, sheet, at).ok()
                != display_text_at(&after.model, sheet, at).ok()
    }

    /// Runs of changed cells of `area`, in pixels of its image.
    fn changed_pixels(
        &self,
        after: &Workbook,
        sheet: SheetId,
        area: &RenderedArea,
        scale: f32,
    ) -> Result<Vec<[u32; 4]>> {
        let geometry = after.sheet_geometry(sheet)?;
        let scale = f64::from(scale);
        let mut pixels = Vec::new();
        let mut push = |row: u32, first: u32, last: u32| {
            let run = viewport_for_range_with_geometry(
                &geometry,
                CellRange::new(CellRef::new(row, first), CellRef::new(row, last)),
            );
            let edge = |from: f32, offset: f32, limit: u32| {
                (f64::from(from - offset) * scale).clamp(0.0, f64::from(limit))
            };
            let left = edge(run.x, area.bounds.x, area.width).floor();
            let top = edge(run.y, area.bounds.y, area.height).floor();
            let right = edge(run.x + run.width, area.bounds.x, area.width).ceil();
            let bottom = edge(run.y + run.height, area.bounds.y, area.height).ceil();
            if right > left && bottom > top {
                pixels.push([
                    left as u32,
                    top as u32,
                    (right - left) as u32,
                    (bottom - top) as u32,
                ]);
            }
        };
        let shown = |start: u32, end: u32, offset: &dyn Fn(u32) -> f32| -> Vec<u32> {
            (start..=end)
                .filter(|index| offset(index + 1) > offset(*index))
                .collect()
        };
        let range = area.range;
        let cols = shown(range.start.col, range.end.col, &|col| geometry.col_x(col));
        for row in shown(range.start.row, range.end.row, &|row| geometry.row_y(row)) {
            let mut run: Option<(u32, u32)> = None;
            for &col in &cols {
                let at = CellRef::new(row, col);
                match (self.cell_changed(after, sheet, at), run) {
                    (true, Some((first, _))) => run = Some((first, col)),
                    (true, None) => run = Some((col, col)),
                    (false, Some((first, last))) => {
                        push(row, first, last);
                        run = None;
                    }
                    (false, None) => {}
                }
            }
            if let Some((first, last)) = run {
                push(row, first, last);
            }
        }
        Ok(pixels)
    }

    /// The range of `around` as it is and as `change` would leave it, in one image. The area's
    /// `range`, `bounds` and `anchor_bounds` are those after the change; `Highlight` outlines
    /// the runs of cells whose entered or shown content differs. The views come with the default
    /// [`CompareOptions`].
    pub fn render_change(
        &self,
        change: ChangeRef,
        around: &RenderAround,
        view: CompareView,
    ) -> Result<RenderedArea> {
        self.render_change_with(change, around, view, &CompareOptions::default())
    }

    /// [`Workbook::render_change`] with `options` for the captions, frames and outlines. The
    /// area's `compared` gives the rectangle of each half in `png`.
    pub fn render_change_with(
        &self,
        change: ChangeRef,
        around: &RenderAround,
        view: CompareView,
        options: &CompareOptions,
    ) -> Result<RenderedArea> {
        let after_workbook = self.after_workbook(&change)?;
        let after_ref = after_workbook.as_ref().unwrap_or(self);
        let before = self.render_around(around)?;
        let after = after_ref.render_around(around)?;
        let pixels = if matches!(view, CompareView::Highlight) || options.changes {
            self.changed_pixels(after_ref, around.anchor.sheet, &after, around.scale)?
        } else {
            Vec::new()
        };
        let (png, compared) = ooxml_raster::compose_view(
            &before.png,
            &after.png,
            view,
            &pixels,
            around.scale,
            options,
        )
        .map_err(Error::Raster)?;
        let (width, height) = ooxml_raster::png_size(&png)
            .ok_or_else(|| Error::Raster("the composed image is not a PNG".to_owned()))?;
        Ok(RenderedArea {
            png,
            width,
            height,
            compared: Some(compared),
            ..after
        })
    }
}
