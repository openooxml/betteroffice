//! Server-side rasterization of a laid-out slide.

use std::sync::{Mutex, PoisonError};

use pptx_raster::{AssetMap, GlyphCache, ImageCache, RenderResources};

use crate::{Error, Presentation, Result};

pub use pptx_raster::{
    Background, MAX_IMAGE_BYTES, MAX_IMAGE_PIXELS, MAX_SLIDE_DIM, MAX_SLIDE_PIXELS,
};

use crate::Anchor;
use crate::labels::{Hit, LabelOptions, Region};

/// How a slide is painted and whether its elements are labelled.
#[derive(Clone, Debug, PartialEq)]
pub struct RenderOptions {
    /// Output scale, e.g. `2.0` for hidpi.
    pub scale: f32,
    pub background: Background,
    /// Scratch pixels every shadow on the slide may blur between them.
    pub max_shadow_pixels: u64,
    /// Draws a label on each region. Off by default; `regions` is returned either way.
    pub labels: Option<LabelOptions>,
}

impl Default for RenderOptions {
    fn default() -> Self {
        let raster = pptx_raster::RenderOptions::default();
        Self {
            scale: raster.scale,
            background: raster.background,
            max_shadow_pixels: raster.max_shadow_pixels,
            labels: None,
        }
    }
}

impl RenderOptions {
    pub(crate) fn raster(&self) -> pptx_raster::RenderOptions {
        pptx_raster::RenderOptions {
            scale: self.scale,
            background: self.background.clone(),
            max_shadow_pixels: self.max_shadow_pixels,
        }
    }
}

/// A rendered slide: PNG bytes, what could not be drawn, and the elements on it.
#[derive(Clone, Debug)]
pub struct RenderedPng {
    pub bytes: Vec<u8>,
    pub width: u32,
    pub height: u32,
    /// Images whose bytes were missing, undecodable, or over budget.
    pub skipped_images: usize,
    /// The skipped images that named a picture part.
    pub unavailable_images: usize,
    pub scale: f32,
    /// Every element at the labelled level, in image pixels; set whether or not labels are drawn.
    pub regions: Vec<Region>,
    hit: Hit,
}

impl PartialEq for RenderedPng {
    fn eq(&self, other: &Self) -> bool {
        self.bytes == other.bytes
            && self.width == other.width
            && self.height == other.height
            && self.skipped_images == other.skipped_images
            && self.unavailable_images == other.unavailable_images
            && self.scale == other.scale
            && self.regions == other.regions
    }
}

impl RenderedPng {
    /// The smallest element under the image pixel (`x`, `y`): a shape, or, at
    /// [`LabelLevel::Paragraph`], the word of text there as a range of its story.
    pub fn hit_test(&self, x: f32, y: f32) -> Option<Anchor> {
        self.hit.at(&self.regions, self.scale, x, y)
    }
}

#[derive(Debug, Clone, Copy, PartialEq, Eq)]
pub struct PngTarget {
    pub slide: usize,
}

/// Glyph outlines and decoded assets shared across every slide one deck
/// exports. Behind `Mutex`es so a [`Presentation`] holding one stays
/// `Send + Sync`.
#[derive(Default)]
pub(crate) struct RenderCaches {
    glyphs: Mutex<GlyphCache>,
    images: Mutex<ImageCache>,
}

impl Presentation {
    /// Rasterizes one slide to deterministic PNG bytes. Media resolves from the
    /// package, so nothing needs registering beyond the fonts
    /// [`Presentation::register_font`] took; a picture the backend cannot draw
    /// is skipped and counted rather than failing the render. Glyph outlines and
    /// decoded images are cached on the deck.
    pub fn render_png(&self, target: PngTarget, options: &RenderOptions) -> Result<RenderedPng> {
        let rendered = self.render_slide(target.slide)?;
        let slide_id = self.slide_ids()?.remove(target.slide);
        let level = options
            .labels
            .map(|labels| labels.level)
            .unwrap_or_default();
        let mut page = self.rasterize(&rendered, &options.raster())?;
        let (hit, mut regions) = Hit::new(self, rendered, &slide_id, level, options.scale)?;
        regions.retain(|region| {
            region.bounds.x < page.width as f32 && region.bounds.y < page.height as f32
        });
        if let Some(labels) = options.labels {
            let marks: Vec<ooxml_raster::Mark> = regions
                .iter()
                .map(|region| ooxml_raster::Mark::new(&region.label, region.bounds))
                .collect();
            page.bytes =
                ooxml_raster::draw_labels(&page.bytes, &marks, labels.style, options.scale)
                    .map_err(Error::Raster)?;
        }
        Ok(RenderedPng {
            bytes: page.bytes,
            width: page.width,
            height: page.height,
            skipped_images: page.skipped_images,
            unavailable_images: page.unavailable_images,
            scale: options.scale,
            regions,
            hit,
        })
    }

    pub(crate) fn rasterize(
        &self,
        rendered: &pptx_render::RenderedSlide,
        options: &pptx_raster::RenderOptions,
    ) -> Result<pptx_raster::RenderedSlide> {
        let mut images: AssetMap<'_> = self
            .media()
            .iter()
            .map(|part| (part.part_path.as_str(), part.bytes.as_slice()))
            .collect();
        let pending: Vec<(&str, Vec<u8>)> = rendered
            .display_list
            .primitives
            .iter()
            .filter_map(|primitive| match primitive {
                pptx_render::Primitive::Image {
                    asset_id: Some(id), ..
                } if id.starts_with("pending-media:") => Some(id.as_str()),
                _ => None,
            })
            .map(|id| self.media_bytes(id).map(|bytes| (id, bytes)))
            .collect::<Result<_>>()?;
        images.extend(pending.iter().map(|(id, bytes)| (*id, bytes.as_slice())));
        let renderer = self.renderer();
        let resources = RenderResources::new(renderer.fonts(), &images)
            .with_label_font(renderer.fallback_font());
        let mut glyphs = self
            .caches()
            .glyphs
            .lock()
            .unwrap_or_else(PoisonError::into_inner);
        let mut cached_images = self
            .caches()
            .images
            .lock()
            .unwrap_or_else(PoisonError::into_inner);
        pptx_raster::render_slide_shared(
            &rendered.display_list,
            &resources,
            options,
            &mut glyphs,
            &mut cached_images,
        )
        .map_err(Error::Raster)
    }
}
