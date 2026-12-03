//! Server-side rasterization of a laid-out slide.

use std::sync::{Mutex, PoisonError};

use betteroffice_fonts::{FontPolicy, FontSubstitution, SubstitutionReason};
use pptx_raster::{AssetMap, GlyphCache, ImageCache, RenderResources};
use pptx_render::{RenderError, SlideRenderer};

use crate::{Error, Presentation, Result};

pub use pptx_raster::{
    Background, MAX_IMAGE_BYTES, MAX_IMAGE_PIXELS, MAX_SLIDE_DIM, MAX_SLIDE_PIXELS, RenderOptions,
    RenderedSlide as RenderedPng,
};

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
        let scope = self.prepare_slide(target.slide)?;
        let package = self.package();
        let rendered = {
            let renderer = self.renderer();
            renderer
                .layout_scoped_slide(package, &scope)
                .map_err(Error::from)
                .and_then(|rendered| Self::with_fonts(&renderer, rendered))
        };
        let (rendered, fallback) = match rendered {
            Err(Error::Render(RenderError::NoFont)) if options.fonts == FontPolicy::Fallback => {
                let fallback = backstop_renderer()?.ok_or(RenderError::NoFont)?;
                let rendered = fallback.layout_scoped_slide(package, &scope)?;
                (rendered, Some(fallback))
            }
            rendered => (rendered?, None),
        };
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
        let shared;
        let renderer = if let Some(renderer) = &fallback {
            renderer
        } else {
            shared = self.renderer();
            &*shared
        };
        let resources = RenderResources::new(renderer.fonts(), &images)
            .with_label_font(renderer.fallback_font());
        let mut local_glyphs = GlyphCache::default();
        let mut shared_glyphs;
        let glyphs = if fallback.is_some() {
            &mut local_glyphs
        } else {
            shared_glyphs = self
                .caches()
                .glyphs
                .lock()
                .unwrap_or_else(PoisonError::into_inner);
            &mut *shared_glyphs
        };
        let mut cached_images = self
            .caches()
            .images
            .lock()
            .unwrap_or_else(PoisonError::into_inner);
        let mut png = pptx_raster::render_slide_shared(
            &rendered.display_list,
            &resources,
            options,
            glyphs,
            &mut cached_images,
        )
        .map_err(Error::Raster)?;
        png.substitutions = rendered
            .font_substitutions
            .iter()
            .map(substitution)
            .collect();
        Ok(png)
    }
}

#[cfg(not(target_arch = "wasm32"))]
fn backstop_renderer() -> Result<Option<SlideRenderer>> {
    let mut renderer = SlideRenderer::new();
    for (bold, italic, bytes) in base_latin::faces() {
        renderer.register_fallback_font(base_latin::FAMILY, bold, italic, bytes)?;
    }
    Ok(Some(renderer))
}

#[cfg(target_arch = "wasm32")]
fn backstop_renderer() -> Result<Option<SlideRenderer>> {
    Ok(None)
}

fn substitution(entry: &pptx_render::FontSubstitution) -> FontSubstitution {
    #[cfg(feature = "fonts")]
    let metric = betteroffice_fonts::resolve_metric_compat_family(&entry.requested_family)
        .is_some_and(|family| family.eq_ignore_ascii_case(&entry.selected_family));
    #[cfg(not(feature = "fonts"))]
    let metric = false;
    FontSubstitution {
        requested: entry.requested_family.clone(),
        used: entry.selected_family.clone(),
        reason: if metric {
            SubstitutionReason::MetricCompatible
        } else {
            SubstitutionReason::Fallback
        },
        runs: entry.runs,
    }
}
