//! Server-side rasterization of a display list.

use std::borrow::Cow;
#[cfg(feature = "render-path-counter")]
use std::cell::Cell;
use std::collections::BTreeMap;
use std::sync::{Mutex, PoisonError};

use betteroffice_fonts::{FontPolicy, FontSubstitution};
use docx_layout::display_list::DisplayList;
use docx_raster::{
    ImageCache, ImageMap, ImageScope, RenderResources, RenderedPage, scoped_image_key,
};
use serde_json::{Number, Value, json};

use crate::font::BackstopFonts;
use crate::requirements::{engine_requirements, json_error, layout_package, render_error};
use crate::{Document, Error, ParseLimits, Result};

#[cfg(feature = "render-path-counter")]
std::thread_local! {
    static MODEL_RENDERS: Cell<usize> = const { Cell::new(0) };
}

const MAX_IMAGE_BYTES: usize = 32 * 1024 * 1024;
const MAX_IMAGES: usize = 256;
pub const MAX_PIXMAP_DIM: u32 = docx_raster::MAX_PAGE_DIM;
pub const MAX_PIXMAP_PIXELS: u64 = docx_raster::MAX_PAGE_PIXELS;

#[derive(Debug, Clone, Copy, PartialEq, Eq)]
pub struct PngTarget {
    pub page: usize,
}

#[derive(Debug, Clone, Copy, PartialEq)]
pub struct RenderOptions {
    pub scale: f32,
    pub fonts: FontPolicy,
}

impl Default for RenderOptions {
    fn default() -> Self {
        Self {
            scale: 1.0,
            fonts: FontPolicy::default(),
        }
    }
}

/// Caller-supplied bytes for relationship ids the display list did not already
/// carry as `data:` URLs, keyed by owning part, plus the decoded images a page
/// leaves for the next — behind a `Mutex` so the document stays `Send + Sync`.
#[derive(Default)]
pub(crate) struct ImageRegistry {
    entries: ImageMap,
    cache: Mutex<ImageCache>,
}

impl ImageRegistry {
    fn register(&mut self, scope: ImageScope<'_>, rel_id: &str, bytes: &[u8]) -> Result<()> {
        if bytes.len() > MAX_IMAGE_BYTES {
            return Err(Error::ResourceLimit(format!(
                "image exceeds {MAX_IMAGE_BYTES} bytes"
            )));
        }
        if rel_id.is_empty() {
            return Err(Error::Image("image relationship id is empty".to_owned()));
        }
        let key = scoped_image_key(scope, rel_id);
        if self.entries.len() >= MAX_IMAGES && !self.entries.contains_key(&key) {
            return Err(Error::ResourceLimit(format!(
                "more than {MAX_IMAGES} images"
            )));
        }
        self.entries.insert(key, bytes.to_vec());
        Ok(())
    }
}

fn validate_render_size(width: u32, height: u32) -> Result<()> {
    if width > MAX_PIXMAP_DIM || height > MAX_PIXMAP_DIM {
        return Err(Error::RenderTooLarge {
            width,
            height,
            max: MAX_PIXMAP_DIM,
        });
    }
    if u64::from(width) * u64::from(height) > MAX_PIXMAP_PIXELS {
        return Err(Error::RenderAreaTooLarge {
            width,
            height,
            max_pixels: MAX_PIXMAP_PIXELS,
        });
    }
    Ok(())
}

/// The pixel extent the raster backend would allocate, or `None` when the
/// backend rejects the number before allocating anything.
fn page_pixels(number: &Number, scale: f32) -> Option<u32> {
    let value = number.as_f64()? * f64::from(scale);
    if !value.is_finite() || value <= 0.0 {
        return None;
    }
    Some(value.ceil().min(f64::from(u32::MAX)) as u32)
}

fn validate_scale(options: &RenderOptions) -> Result<()> {
    if !options.scale.is_finite() || options.scale <= 0.0 {
        return Err(Error::Render("scale must be finite and positive".into()));
    }
    Ok(())
}

impl Document {
    pub fn render_png(&self, target: PngTarget, options: &RenderOptions) -> Result<RenderedPage> {
        docx_parse::nesting::with_nesting_stack(self.nesting_depth, || {
            if !self.renders_from_model() {
                return self.render_png_saved(target, options);
            }
            validate_scale(options)?;
            let Some(rendered) = self.render_png_from_model(target, options).transpose() else {
                return self.render_png_saved(target, options);
            };
            #[cfg(feature = "render-path-counter")]
            MODEL_RENDERS.with(|renders| renders.set(renders.get() + 1));
            rendered
        })
    }

    /// The page laid out from the model, or `None` when its conversion failed or omitted content.
    fn render_png_from_model(
        &self,
        target: PngTarget,
        options: &RenderOptions,
    ) -> Result<Option<RenderedPage>> {
        let package = layout_package(self.model())?;
        let engine = docx_edit::EngineSession::new(1);
        docx_edit::seed_from_parsed_docx(
            engine.doc(),
            self.envelope(),
            self.original_parts.clone(),
            self.source_bytes(),
            self.source_depth,
        )
        .map_err(render_error)?;
        let (converted, aliases, report) =
            self.seeded_display_list(&engine, &package, options.fonts, |request, chains| {
                engine
                    .layout_document_with_regions_retained(request)
                    .map_err(render_error)?;
                Ok(engine.retained_page_display_list(chains, target.page).ok())
            })?;
        let Some((display_list, unreadable)) = converted else {
            return Ok(None);
        };
        if !unreadable.is_empty() {
            return Ok(None);
        }
        self.render_display_list_scaled(&display_list, target.page, options, aliases, Some(report))
            .map(Some)
    }

    /// [`Document::render_png`] through a save and a parse of the saved bytes, in every state.
    // Test hook; not part of the stable API.
    #[doc(hidden)]
    pub fn render_png_saved(
        &self,
        target: PngTarget,
        options: &RenderOptions,
    ) -> Result<RenderedPage> {
        validate_scale(options)?;
        let bytes = self.save()?;
        let (parsed, parts, depth) = docx_parse::s9::parse_docx_s9_wire_parts_with_depth(
            &bytes,
            docx_parse::S9ParseOptions {
                detect_variables: false,
                source_ordinals: true,
                ..Default::default()
            },
            &ParseLimits::default(),
        )?;
        docx_parse::nesting::with_nesting_stack(depth, || {
            let package = serde_json::to_value(&parsed.document.package).map_err(json_error)?;
            let engine = docx_edit::EngineSession::new(1);
            docx_edit::seed_from_parsed_docx(engine.doc(), parsed, parts, &bytes, depth)
                .map_err(render_error)?;
            let (display_list, aliases, report) =
                self.seeded_display_list(&engine, &package, options.fonts, |request, chains| {
                    let output = engine
                        .layout_document_with_regions_json(request)
                        .map_err(render_error)?;
                    let mut output: Value = docx_parse::json::reparse_scanned_model(&output, depth)
                        .map_err(|error| match error {
                            docx_parse::ParseError::Canonical(message) => Error::Render(message),
                            error => error.into(),
                        })?;
                    output["fontChains"] = json!(chains);
                    docx_layout::build_display_list_from_layout(output).map_err(Error::Render)
                })?;
            self.render_display_list_scaled(
                &display_list,
                target.page,
                options,
                aliases,
                Some(report),
            )
        })
    }

    /// How many [`Document::render_png`] calls on this thread laid out from the model.
    // Test hook; not part of the stable API.
    #[cfg(feature = "render-path-counter")]
    #[doc(hidden)]
    pub fn model_renders() -> usize {
        MODEL_RENDERS.with(Cell::get)
    }

    pub(crate) fn seeded_display_list<T>(
        &self,
        engine: &docx_edit::EngineSession,
        package: &Value,
        policy: FontPolicy,
        layout: impl FnOnce(&str, &BTreeMap<String, Vec<u32>>) -> Result<T>,
    ) -> Result<(T, BackstopFonts, Vec<FontSubstitution>)> {
        let mut request = docx_edit::layout_request::region_layout_request(package, 24.0);
        request["measurement"] = docx_edit::layout_request::measurement(package);
        let mut fonts = self.fonts.lock().unwrap_or_else(PoisonError::into_inner);
        let requirements = engine_requirements(engine, &request)?;
        #[cfg(feature = "fonts")]
        fonts.resolve(&self.font_manager, &requirements)?;
        let mut aliases = BackstopFonts::new();
        fonts.backstop(&requirements, policy, &mut aliases);
        let report = fonts.substitutions(&crate::font::run_counts(&requirements), &aliases);
        #[cfg(feature = "fonts")]
        let mut chains = fonts.layout_chains(&requirements);
        #[cfg(not(feature = "fonts"))]
        let mut chains: BTreeMap<String, Vec<u32>> = fonts
            .chains
            .iter()
            .map(|(key, ids)| (key.clone(), ids.iter().map(|id| id.to_u32()).collect()))
            .collect();
        chains.extend(
            aliases
                .iter()
                .map(|(key, (id, _))| (key.clone(), vec![id.to_u32()])),
        );
        request["measurement"]["fontChains"] = json!(chains);
        let request = request.to_string();
        let display_list = docx_layout::with_measure_font_store(&mut fonts.store, || {
            layout(request.as_str(), &chains)
        });
        drop(fonts);
        Ok((display_list?, aliases, report))
    }

    /// Supplies bytes for one relationship id the display list left
    /// unresolved, scoped to the part that owns the id. Images are capped at
    /// 256 and each at 32 MiB.
    pub fn register_image(
        &mut self,
        scope: ImageScope<'_>,
        rel_id: &str,
        bytes: &[u8],
    ) -> Result<()> {
        self.images.register(scope, rel_id, bytes)
    }

    /// Rasterizes one display-list page to deterministic PNG bytes. A page past
    /// [`MAX_PIXMAP_DIM`] or [`MAX_PIXMAP_PIXELS`] is refused before any surface
    /// is allocated; an image the backend cannot draw is drawn as a placeholder
    /// in its frame and counted.
    /// Glyph outlines and decoded images are cached on the document, so a page
    /// reuses what earlier pages extracted and decoded; an export past either
    /// cache's cap re-does what it evicted.
    pub fn render_display_list_png(
        &self,
        display_list: &DisplayList,
        page_ordinal: usize,
    ) -> Result<RenderedPage> {
        self.render_display_list_png_with_options(
            display_list,
            page_ordinal,
            &RenderOptions::default(),
        )
    }

    /// [`Document::render_display_list_png`] under `options`, whose `scale` and
    /// `fonts` apply; the substitutions count the page's text runs.
    pub fn render_display_list_png_with_options(
        &self,
        display_list: &DisplayList,
        page_ordinal: usize,
        options: &RenderOptions,
    ) -> Result<RenderedPage> {
        validate_scale(options)?;
        docx_parse::nesting::with_nesting_stack(self.nesting_depth, || {
            self.render_display_list_scaled(
                display_list,
                page_ordinal,
                options,
                BackstopFonts::new(),
                None,
            )
        })
    }

    pub(crate) fn render_display_list_scaled(
        &self,
        display_list: &DisplayList,
        page_ordinal: usize,
        options: &RenderOptions,
        mut aliases: BackstopFonts,
        report: Option<Vec<FontSubstitution>>,
    ) -> Result<RenderedPage> {
        let scale = options.scale;
        if let Some(page) = display_list.pages.get(page_ordinal)
            && let (Some(width), Some(height)) = (
                page_pixels(&page.width, scale),
                page_pixels(&page.height, scale),
            )
        {
            validate_render_size(width, height)?;
        }
        let mut fonts = self.fonts.lock().unwrap_or_else(PoisonError::into_inner);
        let page_report = self.prepare_display_fonts(
            &mut fonts,
            display_list,
            page_ordinal,
            options.fonts,
            report.is_none(),
            &mut aliases,
        )?;
        let mut images = self
            .images
            .cache
            .lock()
            .unwrap_or_else(PoisonError::into_inner);
        let crate::font::FontRegistry {
            store,
            chains,
            glyphs,
            ..
        } = &mut *fonts;
        let chains = if aliases.is_empty() {
            Cow::Borrowed(&*chains)
        } else {
            let mut chains = chains.clone();
            chains.extend(aliases.into_iter().map(|(key, (id, _))| (key, vec![id])));
            Cow::Owned(chains)
        };
        let resources = RenderResources::new(store, &chains, &self.images.entries);
        let mut rendered = docx_raster::render_page_cached_scaled(
            display_list,
            page_ordinal,
            &resources,
            glyphs,
            &mut images,
            scale,
        )
        .map_err(Error::Render)?;
        rendered.substitutions = report.unwrap_or(page_report);
        Ok(rendered)
    }
}
