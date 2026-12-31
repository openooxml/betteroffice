//! Server-side rasterization of a laid-out slide.

use std::sync::{Mutex, PoisonError};

use pptx_edit::DeckSession;
use pptx_raster::{AssetMap, GlyphCache, ImageCache, RenderResources};
use pptx_render::SlideRenderer;

use crate::{Error, Presentation, Result, font_substitutions};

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
        let (rendered, fallback) = self.render_slide_with_renderer(target.slide, options.fonts)?;
        self.rasterize(&self.session, &rendered, fallback.as_ref(), options)
    }

    /// Lays the zero-based `slide` out once and lends the result with a painter for it.
    ///
    /// For betteroffice-agents, no promise.
    #[doc(hidden)]
    pub fn with_rendered_slide<T, E: From<Error>>(
        &self,
        slide: usize,
        finish: impl FnOnce(
            &pptx_render::RenderedSlide,
            &dyn Fn(f32) -> Result<RenderedPng>,
        ) -> std::result::Result<T, E>,
    ) -> std::result::Result<T, E> {
        let (rendered, fallback) =
            self.render_slide_with_renderer(slide, RenderOptions::default().fonts)?;
        finish(&rendered, &|scale| {
            let options = RenderOptions {
                scale,
                ..RenderOptions::default()
            };
            self.rasterize(&self.session, &rendered, fallback.as_ref(), &options)
        })
    }

    /// [`Self::with_rendered_slide`] for the deck as accepting the pending proposal `id` would
    /// leave it. `pick` chooses the zero-based slide there; `finish` gets it back with the slide.
    ///
    /// For betteroffice-agents, no promise.
    #[doc(hidden)]
    pub fn with_proposed_slide<T, E: From<Error>>(
        &self,
        id: &str,
        pick: impl FnOnce(&DeckSession) -> std::result::Result<Option<usize>, E>,
        finish: impl FnOnce(
            Option<(
                usize,
                &pptx_render::RenderedSlide,
                &dyn Fn(f32) -> Result<RenderedPng>,
            )>,
        ) -> std::result::Result<T, E>,
    ) -> std::result::Result<T, E> {
        let session = self
            .session
            .proposal_preview_session(id)
            .map_err(Error::from)?;
        let Some(slide) = pick(&session)? else {
            return finish(None);
        };
        let (rendered, fallback) =
            self.render_session_slide(&session, slide, RenderOptions::default().fonts)?;
        let paint = |scale| {
            let options = RenderOptions {
                scale,
                ..RenderOptions::default()
            };
            self.rasterize(&session, &rendered, fallback.as_ref(), &options)
        };
        finish(Some((slide, &rendered, &paint)))
    }

    fn rasterize(
        &self,
        session: &DeckSession,
        rendered: &pptx_render::RenderedSlide,
        fallback: Option<&SlideRenderer>,
        options: &RenderOptions,
    ) -> Result<RenderedPng> {
        let mut images: AssetMap<'_> = session
            .package()
            .media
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
            .map(|id| Ok((id, session.media_bytes(id)?)))
            .collect::<Result<_>>()?;
        images.extend(pending.iter().map(|(id, bytes)| (*id, bytes.as_slice())));
        let shared;
        let renderer = if let Some(renderer) = fallback {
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
        png.substitutions = font_substitutions(rendered);
        Ok(png)
    }
}

#[cfg(not(target_arch = "wasm32"))]
pub(super) fn backstop_renderer() -> Result<Option<SlideRenderer>> {
    let mut renderer = SlideRenderer::new();
    for (bold, italic, bytes) in base_latin::faces() {
        renderer.register_fallback_font(base_latin::FAMILY, bold, italic, bytes)?;
    }
    Ok(Some(renderer))
}

#[cfg(target_arch = "wasm32")]
pub(super) fn backstop_renderer() -> Result<Option<SlideRenderer>> {
    Ok(None)
}
