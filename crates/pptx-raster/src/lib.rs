//! Native raster backend: paints a slide display list to a png via tiny-skia.
//! Server-side twin of the browser's canvas backend.

#[cfg(target_arch = "wasm32")]
compile_error!("betteroffice-pptx-raster is server-side only");

mod blur;
mod font;
#[cfg(feature = "pdf")]
mod pdf_pictures;
use ooxml_raster::svg;
#[cfg(feature = "pdf")]
#[doc(hidden)]
pub use pdf_pictures::PdfPictures;

/// Entry points for the fuzz targets in `fuzz/`; not a stable API.
#[cfg(feature = "fuzzing")]
#[doc(hidden)]
pub mod fuzzing {
    pub use ooxml_raster::svg::{SvgImage, parse as parse_svg};

    /// Decodes `bytes` as a picture on a slide with `pixels` of its image
    /// budget left, as a slide render would, returning the decoded size.
    pub fn decode(bytes: &[u8], pixels: u64) -> Option<(u32, u32)> {
        let pixels = pixels.min(crate::MAX_SLIDE_IMAGE_PIXELS);
        let mut budget = crate::ImageBudget {
            pixels: crate::MAX_SLIDE_IMAGE_PIXELS - pixels,
            bytes: crate::MAX_SLIDE_IMAGE_BYTES - pixels * 8,
            ..Default::default()
        };
        let image = budget.decode(bytes, &[])?;
        Some((image.pixmap.width(), image.pixmap.height()))
    }
}

pub use font::GlyphCache;
pub use svg::{
    MAX_SVG_ATTRIBUTES, MAX_SVG_BYTES, MAX_SVG_COLLECT_WORK, MAX_SVG_DEPTH,
    MAX_SVG_ELEMENT_ATTRIBUTES, MAX_SVG_EXPANDED_BYTES, MAX_SVG_EXPANDED_NODES,
    MAX_SVG_GRADIENT_STOPS, MAX_SVG_INHERIT_WORK, MAX_SVG_LAYER_DEPTH, MAX_SVG_NAMESPACES,
    MAX_SVG_NODES, MAX_SVG_OVERDRAW, MAX_SVG_PAINT_BYTES, MAX_SVG_PATH_BYTES, MAX_SVG_RASTER_DIM,
    MAX_SVG_RENDER_WORK, MAX_SVG_SANITIZED_BYTES, MAX_SVG_SELECTOR_BYTES, MAX_SVG_SELECTOR_PARTS,
    MAX_SVG_STROKE_SPAN, MAX_SVG_STROKE_VERBS, MAX_SVG_STYLE_COPIES, MAX_SVG_STYLE_RULES,
    MAX_SVG_STYLE_WORK, MAX_SVG_VALUE_BYTES, SVG_MEMORY_ENVELOPE, SVG_TIME_ENVELOPE, SvgRefusal,
};

use std::collections::hash_map::DefaultHasher;
use std::collections::{HashMap, VecDeque};
use std::hash::{Hash, Hasher};
use std::io::Cursor;
use std::sync::{Arc, OnceLock};

use ooxml_drawingml::GeometryPathCommand;
use ooxml_drawingml::camera::QuarterTurn;
use ooxml_raster::{clip_dashed_polyline, clipped_dash_outline, encode_png, stroke_path_length};
use ooxml_text::{FontId, FontStore};
use pptx_render::line_ends::{LineEnd, is_connector, line_ends};
use pptx_render::{
    GradientType, ImageCrop, ImageDestination, ImageTile, Paint as SlidePaint, Primitive,
    Shadow as SlideShadow, Stroke as SlideStroke, StrokeEnd, SurfaceDisplayList,
    Transform as SlideTransform,
};
use tiny_skia::{
    Color, FillRule, FilterQuality, GradientStop, IntRect, IntSize, LinearGradient, Mask, Paint,
    Path, PathBuilder, Pattern, Pixmap, PixmapPaint, Point, RadialGradient, Rect, Shader,
    SpreadMode, Stroke, StrokeDash, Transform,
};

/// Media bytes keyed by the `asset_id` an image primitive carries — an OPC part
/// path such as `ppt/media/image1.png`. Unlike a DOCX relationship id, that path
/// is already package-absolute, so no scoping key is needed. Entries borrow the
/// package, so building one costs pointers rather than a copy of every picture.
pub type AssetMap<'a> = HashMap<&'a str, &'a [u8]>;

/// One rendered slide's longest side.
pub const MAX_SLIDE_DIM: u32 = 16_384;
/// One rendered slide's surface.
pub const MAX_SLIDE_PIXELS: u64 = 16_777_216;
/// One decoded image, at twice the surface a slide may allocate.
pub const MAX_IMAGE_PIXELS: u64 = 33_554_432;
/// Render work all of one slide's SVG and metafile pictures may spend
/// together: twice what one picture may, about two seconds.
pub const MAX_SLIDE_SVG_WORK: u64 = 2 * MAX_SVG_RENDER_WORK;
/// Every image decoded for one slide, at four times that surface.
pub const MAX_SLIDE_IMAGE_PIXELS: u64 = 67_108_864;
/// One decoded image's source buffer plus the pixmap it converts to, at
/// [`MAX_IMAGE_PIXELS`] of RGBA8.
pub const MAX_IMAGE_BYTES: u64 = 268_435_456;
/// The same, summed across every image one slide decodes.
pub const MAX_SLIDE_IMAGE_BYTES: u64 = 536_870_912;
/// Decoded pixmaps one [`ImageCache`] retains, at the bytes one slide's decodes
/// may cost. Past the cap the oldest insertion evicts first.
const MAX_CACHED_IMAGE_BYTES: u64 = MAX_SLIDE_IMAGE_BYTES;
/// Scratch pixels every shadow on one slide may blur between them, eight full surfaces.
/// A slide may carry 100_000 shapes and each shadow blurs its own buffer six times over.
pub const MAX_SHADOW_PIXELS: u64 = 134_217_728;

const PLACEHOLDER_STROKE: &str = "#8a94a6";
const PLACEHOLDER_LABEL: &str = "#5d6675";
const PLACEHOLDER_LABEL_PX: f32 = 12.0;

/// Fonts and media the display list refers to by id.
pub struct RenderResources<'a> {
    pub fonts: &'a FontStore,
    pub images: &'a AssetMap<'a>,
    /// Face for placeholder labels. Without one the dashed box still draws, but
    /// its label does not.
    pub label_font: Option<FontId>,
}

impl<'a> RenderResources<'a> {
    pub fn new(fonts: &'a FontStore, images: &'a AssetMap<'a>) -> Self {
        Self {
            fonts,
            images,
            label_font: None,
        }
    }

    pub fn with_label_font(mut self, font: Option<FontId>) -> Self {
        self.label_font = font;
        self
    }
}

/// What fills the pixels the slide's own primitives leave uncovered.
#[derive(Clone, Debug, Default, PartialEq, Eq)]
pub enum Background {
    /// Opaque white under the display list's own background — what the editor
    /// shows.
    #[default]
    Slide,
    /// Fully transparent, so the slide composites onto whatever is behind it.
    Transparent,
    /// A solid color under the display list's own background.
    Color(String),
}

#[derive(Clone, Debug, PartialEq)]
pub struct RenderOptions {
    /// Output scale, e.g. `2.0` for hidpi. The display list stays in CSS px;
    /// only the pixmap and its transform grow.
    pub scale: f32,
    pub background: Background,
    /// Scratch pixels every shadow on the slide may blur between them.
    pub max_shadow_pixels: u64,
    /// Whether a render with no face for a family draws the built-in one or fails.
    pub fonts: betteroffice_fonts::FontPolicy,
}

impl Default for RenderOptions {
    fn default() -> Self {
        Self {
            scale: 1.0,
            background: Background::default(),
            max_shadow_pixels: MAX_SHADOW_PIXELS,
            fonts: betteroffice_fonts::FontPolicy::default(),
        }
    }
}

/// Png bytes plus what the render could not draw.
#[derive(Clone, PartialEq, Eq)]
pub struct RenderedSlide {
    pub bytes: Vec<u8>,
    pub width: u32,
    pub height: u32,
    /// Images whose bytes were missing, undecodable, or over budget. These are
    /// skipped and counted rather than failing the render.
    pub skipped_images: usize,
    /// The skipped images that named a picture part, leaving out frames with
    /// no image to draw.
    pub unavailable_images: usize,
    /// Stand-in faces drawn for requested families; filled by the facade.
    pub substitutions: Vec<betteroffice_fonts::FontSubstitution>,
}

impl std::fmt::Debug for RenderedSlide {
    fn fmt(&self, f: &mut std::fmt::Formatter<'_>) -> std::fmt::Result {
        f.debug_struct("RenderedSlide")
            .field("width", &self.width)
            .field("height", &self.height)
            .field("bytes", &self.bytes.len())
            .field("skipped_images", &self.skipped_images)
            .field("unavailable_images", &self.unavailable_images)
            .finish()
    }
}

/// Paint a slide display list and encode it as png bytes.
pub fn render_png(
    dl: &SurfaceDisplayList,
    resources: &RenderResources<'_>,
) -> Result<Vec<u8>, String> {
    let mut glyphs = GlyphCache::default();
    Ok(render_slide_cached(dl, resources, &RenderOptions::default(), &mut glyphs)?.bytes)
}

/// Paint a slide display list at `options.scale`.
pub fn render_slide(
    dl: &SurfaceDisplayList,
    resources: &RenderResources<'_>,
    options: &RenderOptions,
) -> Result<RenderedSlide, String> {
    let mut glyphs = GlyphCache::default();
    render_slide_cached(dl, resources, options, &mut glyphs)
}

/// The same, reusing glyph outlines an earlier slide extracted. The cache binds
/// to the font store that fills it and refuses any other.
pub fn render_slide_cached(
    dl: &SurfaceDisplayList,
    resources: &RenderResources<'_>,
    options: &RenderOptions,
    glyphs: &mut GlyphCache,
) -> Result<RenderedSlide, String> {
    render_slide_shared(dl, resources, options, glyphs, &mut ImageCache::default())
}

/// The same, also sharing decoded assets across slides through `images`.
pub fn render_slide_shared(
    dl: &SurfaceDisplayList,
    resources: &RenderResources<'_>,
    options: &RenderOptions,
    glyphs: &mut GlyphCache,
    images: &mut ImageCache,
) -> Result<RenderedSlide, String> {
    if !options.scale.is_finite() || options.scale <= 0.0 {
        return Err("render scale must be finite and positive".to_string());
    }
    if resources.fonts.font_count() == 0 && dl.has_glyphs() {
        return Err(pptx_render::RenderError::NoFont.to_string());
    }
    let width = surface_dimension(dl.width, options.scale, "slide width")?;
    let height = surface_dimension(dl.height, options.scale, "slide height")?;
    if width > MAX_SLIDE_DIM || height > MAX_SLIDE_DIM {
        return Err(format!(
            "slide is {width}x{height}px, past the {MAX_SLIDE_DIM}px limit"
        ));
    }
    if u64::from(width) * u64::from(height) > MAX_SLIDE_PIXELS {
        return Err(format!(
            "slide is {width}x{height}px, past the {MAX_SLIDE_PIXELS}px limit"
        ));
    }

    let mut pixmap = Pixmap::new(width, height).ok_or("invalid pixmap size".to_string())?;
    match &options.background {
        Background::Slide => pixmap.fill(Color::WHITE),
        Background::Transparent => pixmap.fill(Color::TRANSPARENT),
        Background::Color(color) => pixmap.fill(parse_color(color)?),
    }

    let base = Transform::from_scale(options.scale, options.scale);
    if let Some(background) = &dl.background {
        let rect = frame_rect(0.0, 0.0, dl.width, dl.height)?;
        let paint = shader_paint(background, 0.0, 0.0, dl.width, dl.height)?;
        pixmap.fill_rect(rect, &paint, base, None);
    }

    let mut painter = Painter {
        pixmap: &mut pixmap,
        scale: options.scale,
        resources,
        glyphs,
        images,
        image_budget: ImageBudget::default(),
        asset_hashes: HashMap::new(),
        shape_clip_cache: None,
        mask_pool: Vec::new(),
        skipped_images: 0,
        unavailable_images: 0,
        shadows: ShadowPainter {
            scale: options.scale,
            surface: [width as f32, height as f32],
            shadow_pixels: 0,
            max_shadow_pixels: options.max_shadow_pixels,
            max_dimension: u32::MAX,
        },
    };
    for primitive in &dl.primitives {
        painter.paint(primitive, base, None)?;
    }
    let skipped_images = painter.skipped_images;
    let unavailable_images = painter.unavailable_images;

    Ok(RenderedSlide {
        bytes: encode_png(pixmap, width, height)?,
        width,
        height,
        skipped_images,
        unavailable_images,
        substitutions: Vec::new(),
    })
}

struct ShadowGeometry<'a> {
    path: Path,
    commands: &'a [GeometryPathCommand],
    fill: bool,
    stroke: Option<&'a SlideStroke>,
}

fn shadow_geometry<'a>(
    shadow: &'a SlideShadow,
    path: &Path,
    commands: &'a [GeometryPathCommand],
    stroke: Option<&'a SlideStroke>,
    [x, y, w, h]: [f32; 4],
) -> Vec<ShadowGeometry<'a>> {
    if shadow.paths.is_empty() {
        return vec![ShadowGeometry {
            path: path.clone(),
            commands,
            fill: true,
            stroke,
        }];
    }
    shadow
        .paths
        .iter()
        .filter_map(|part| {
            Some(ShadowGeometry {
                path: geometry_path(&part.path, x, y, w, h)?,
                commands: &part.path,
                fill: part.fill,
                stroke: part.stroke.as_ref(),
            })
        })
        .collect()
}

fn shadow_bounds(paths: &[ShadowGeometry<'_>], placed: Transform) -> Option<Rect> {
    let mut bounds: Option<Rect> = None;
    for part in paths {
        let Some(path) = part.path.clone().transform(placed) else {
            continue;
        };
        let next = path.bounds();
        bounds = Some(match bounds {
            None => next,
            Some(previous) => Rect::from_ltrb(
                previous.left().min(next.left()),
                previous.top().min(next.top()),
                previous.right().max(next.right()),
                previous.bottom().max(next.bottom()),
            )?,
        });
    }
    bounds
}

fn stroke_end_reach(end: Option<&StrokeEnd>) -> f32 {
    end.filter(|end| {
        matches!(
            end.kind.as_str(),
            "triangle" | "stealth" | "arrow" | "diamond" | "oval"
        )
    })
    .map_or(0.0, |end| end.width.max(end.length))
}

fn shadow_reach(paths: &[ShadowGeometry<'_>], shadow: &SlideShadow, scale: f32) -> f32 {
    paths
        .iter()
        .filter_map(|part| part.stroke)
        .map(|stroke| {
            stroke
                .width
                .max(stroke_end_reach(stroke.head_end.as_ref()))
                .max(stroke_end_reach(stroke.tail_end.as_ref()))
        })
        .fold(0.0, f32::max)
        * scale
        * shadow.scale_x.abs().max(shadow.scale_y.abs())
        * 2.0
}

fn surface_dimension(value: f32, scale: f32, label: &str) -> Result<u32, String> {
    let scaled = value * scale;
    if !scaled.is_finite() || scaled <= 0.0 {
        return Err(format!("{label} must be finite and positive"));
    }
    Ok((scaled.ceil() as u32).max(1))
}

/// Clip masks kept for reuse. A full-surface mask is one byte per pixel
/// (~2 MB at 1080p); nested primitives hold at most a handful at once, so a
/// pool this size lets every clip refill a buffer instead of allocating one.
const MAX_POOLED_MASKS: usize = 4;

struct Painter<'a, 'b> {
    pixmap: &'a mut Pixmap,
    scale: f32,
    shadows: ShadowPainter,
    resources: &'a RenderResources<'b>,
    glyphs: &'a mut GlyphCache,
    images: &'a mut ImageCache,
    image_budget: ImageBudget,
    asset_hashes: HashMap<String, u64>,
    shape_clip_cache: Option<ShapeClipCache>,
    mask_pool: Vec<Mask>,
    skipped_images: usize,
    unavailable_images: usize,
}

struct ShapeClipCache {
    commands: Vec<GeometryPathCommand>,
    frame: [f32; 4],
    transform: Transform,
    mask: Arc<Mask>,
}

impl Painter<'_, '_> {
    fn paint(
        &mut self,
        primitive: &Primitive,
        base: Transform,
        clip: Option<&Mask>,
    ) -> Result<(), String> {
        let transform = base.pre_concat(local_transform(primitive));
        match primitive {
            Primitive::Shape {
                x,
                y,
                w,
                h,
                geometry,
                path,
                fill,
                stroke,
                clip: shape_clip,
                even_odd,
                shadow,
                ..
            } => self.paint_shape(
                *x,
                *y,
                *w,
                *h,
                geometry,
                path,
                fill.as_ref(),
                stroke.as_ref(),
                shadow.as_ref(),
                transform,
                clip,
                shape_clip.as_deref(),
                *even_odd,
            ),
            Primitive::Image {
                x,
                y,
                w,
                h,
                asset_id,
                effects,
                crop,
                destination,
                tile,
                path,
                stroke,
                shadow,
                ..
            } => self.paint_image(
                *x,
                *y,
                *w,
                *h,
                asset_id.as_deref(),
                effects,
                *crop,
                *destination,
                *tile,
                path.as_deref(),
                stroke.as_ref(),
                shadow.as_ref(),
                transform,
                clip,
            ),
            Primitive::TextBox {
                x,
                y,
                w,
                h,
                lines,
                overflow,
                ..
            } => {
                if lines.is_empty() {
                    return Ok(());
                }
                let inner = if *overflow {
                    None
                } else {
                    let Some(inner) = self.clipped(clip, *x, *y, *w, *h, transform)? else {
                        return Ok(());
                    };
                    Some(inner)
                };
                let outcome = font::paint_lines(
                    self.pixmap,
                    self.resources,
                    self.glyphs,
                    lines,
                    transform,
                    inner.as_ref().or(clip),
                );
                if let Some(inner) = inner {
                    self.return_mask(inner);
                }
                outcome
            }
            Primitive::Placeholder {
                x, y, w, h, label, ..
            } => self.paint_placeholder(*x, *y, *w, *h, label.as_deref(), transform, clip),
            Primitive::Chart {
                x,
                y,
                w,
                h,
                primitives,
                ..
            }
            | Primitive::Table {
                x,
                y,
                w,
                h,
                primitives,
                ..
            } => {
                let Some(inner) = self.clipped(clip, *x, *y, *w, *h, transform)? else {
                    return Ok(());
                };
                let outcome = primitives
                    .iter()
                    .try_for_each(|child| self.paint(child, transform, Some(&inner)));
                self.return_mask(inner);
                outcome
            }
        }
    }

    /// The clip a child paints under: `clip` narrowed to this primitive's box.
    /// `None` means the box lands off the surface, so nothing inside it can
    /// draw and the mask is never allocated.
    fn clipped(
        &mut self,
        clip: Option<&Mask>,
        x: f32,
        y: f32,
        w: f32,
        h: f32,
        transform: Transform,
    ) -> Result<Option<Mask>, String> {
        let Ok(rect) = frame_rect(x, y, w, h) else {
            return Ok(None);
        };
        self.clipped_path(clip, PathBuilder::from_rect(rect), transform)
    }

    /// A full-surface mask buffer for the next clip: taken from the pool when
    /// one was returned, otherwise allocated. Its contents are unspecified;
    /// every caller fills (or clears) the whole buffer before reading it.
    fn take_mask(&mut self) -> Result<Mask, String> {
        match self.mask_pool.pop() {
            Some(mask) => Ok(mask),
            None => Mask::new(self.pixmap.width(), self.pixmap.height())
                .ok_or("invalid clip mask size".to_string()),
        }
    }

    /// Hand a clip mask back for reuse once the primitive holding it is done.
    fn return_mask(&mut self, mask: Mask) {
        if self.mask_pool.len() < MAX_POOLED_MASKS {
            self.mask_pool.push(mask);
        }
    }

    fn clipped_path(
        &mut self,
        clip: Option<&Mask>,
        path: Path,
        transform: Transform,
    ) -> Result<Option<Mask>, String> {
        let Some(path) = path.transform(transform) else {
            return Ok(None);
        };
        let bounds = path.bounds();
        let (width, height) = (self.pixmap.width() as f32, self.pixmap.height() as f32);
        if bounds.right() <= 0.0
            || bounds.bottom() <= 0.0
            || bounds.left() >= width
            || bounds.top() >= height
        {
            return Ok(None);
        }
        let reused = !self.mask_pool.is_empty();
        let mut mask = self.take_mask()?;
        // The path already carries the transform, so the mask takes identity.
        let Some((path, placed)) = ooxml_raster::fill_geometry(&path, Transform::identity()) else {
            if reused {
                mask.clear();
            }
            return Ok(Some(mask));
        };
        match clip {
            Some(existing) => {
                mask.data_mut().copy_from_slice(existing.data());
                mask.intersect_path(&path, FillRule::Winding, true, placed);
            }
            None => {
                if reused {
                    mask.clear();
                }
                mask.fill_path(&path, FillRule::Winding, true, placed);
            }
        }
        Ok(Some(mask))
    }

    #[allow(clippy::too_many_arguments)]
    fn paint_shape(
        &mut self,
        x: f32,
        y: f32,
        w: f32,
        h: f32,
        geometry: &str,
        commands: &[GeometryPathCommand],
        fill: Option<&SlidePaint>,
        stroke: Option<&SlideStroke>,
        shadow: Option<&SlideShadow>,
        transform: Transform,
        clip: Option<&Mask>,
        shape_clip: Option<&[GeometryPathCommand]>,
        even_odd: bool,
    ) -> Result<(), String> {
        let Some(path) = geometry_path(commands, x, y, w, h) else {
            return Ok(());
        };
        let mask = if let Some(commands) = shape_clip {
            let frame = [x, y, w, h];
            if clip.is_none()
                && let Some(cached) = &self.shape_clip_cache
                && cached.commands == commands
                && cached.frame == frame
                && cached.transform == transform
            {
                Some(cached.mask.clone())
            } else {
                let Some(path) = geometry_path(commands, x, y, w, h) else {
                    return Ok(());
                };
                let Some(mask) = self.clipped_path(clip, path, transform)? else {
                    return Ok(());
                };
                let mask = Arc::new(mask);
                if clip.is_none() {
                    self.shape_clip_cache = Some(ShapeClipCache {
                        commands: commands.to_vec(),
                        frame,
                        transform,
                        mask: mask.clone(),
                    });
                }
                Some(mask)
            }
        } else {
            None
        };
        let clip = mask.as_deref().or(clip);
        let rule = if even_odd {
            FillRule::EvenOdd
        } else {
            FillRule::Winding
        };
        let is_connector = is_connector(geometry);
        if let Some(shadow) = shadow {
            let layer = self.shadows.paint_shadow(
                x,
                y,
                w,
                h,
                &path,
                commands,
                fill,
                stroke,
                shadow,
                is_connector,
                transform,
            )?;
            self.composite_shadow(layer, clip);
        }
        if let Some(fill) = fill {
            let paint = shader_paint(fill, x, y, w, h)?;
            let mut target = self.pixmap.as_mut();
            ooxml_raster::fill_path(&mut target, &path, &paint, rule, transform, clip);
        }
        if let Some(stroke) = stroke {
            self.stroke_path(&path, stroke, [x, y, w, h], transform, clip)?;
            paint_line_ends(
                self.pixmap,
                commands,
                stroke,
                [x, y, w, h],
                is_connector,
                transform,
                clip,
            )?;
        }
        if let Some(mask) = mask
            && let Ok(inner) = Arc::try_unwrap(mask)
        {
            self.return_mask(inner);
        }
        Ok(())
    }

    #[allow(clippy::too_many_arguments)]
    fn paint_image(
        &mut self,
        x: f32,
        y: f32,
        w: f32,
        h: f32,
        asset_id: Option<&str>,
        effects: &[pptx_render::ImageEffect],
        crop: ImageCrop,
        destination: Option<ImageDestination>,
        tile: Option<ImageTile>,
        commands: Option<&[GeometryPathCommand]>,
        stroke: Option<&SlideStroke>,
        shadow: Option<&SlideShadow>,
        transform: Transform,
        clip: Option<&Mask>,
    ) -> Result<(), String> {
        let Ok(frame) = frame_rect(x, y, w, h) else {
            return Ok(());
        };
        let outline = match commands {
            Some(commands) => geometry_path(commands, x, y, w, h),
            None => Some(PathBuilder::from_rect(frame)),
        };
        let Some(outline) = outline else {
            return Ok(());
        };
        let (kept_x, kept_y) = crop.kept();
        let destination = destination.map_or(Some(frame), |rect| {
            Rect::from_xywh(rect.x, rect.y, rect.w, rect.h)
        });
        let bounded = !crop.is_whole() || commands.is_some();
        let mut mask = None;
        let mut decoded: Option<(Arc<Pixmap>, Transform)> = None;
        let mut opaque = None;
        if let Some(destination) = destination.filter(|_| kept_x > 0.0 && kept_y > 0.0) {
            if bounded {
                let Some(bound) = self.clipped_path(clip, outline.clone(), transform)? else {
                    return Ok(());
                };
                mask = Some(bound);
            }
            match asset_id.and_then(|asset_id| self.decode(asset_id, effects)) {
                Some(image) => {
                    let tiled = tile.and_then(|tile| {
                        let size =
                            tile_size(destination.width(), destination.height(), self.scale)?;
                        tiled_fill(&image.pixmap, image.intrinsic, crop, tile, size)
                    });
                    let (surface, crop) = match tiled {
                        Some(surface) => (Arc::new(surface), ImageCrop::default()),
                        None => {
                            opaque = Some(image.opaque);
                            (image.pixmap, crop)
                        }
                    };
                    let quarter_turn = image.quarter_turn.filter(|_| tile.is_none());
                    let size = (surface.width(), surface.height());
                    let fit = photo_fit(size, quarter_turn, crop, destination);
                    decoded = Some((surface, fit));
                }
                None => {
                    self.skipped_images += 1;
                    self.unavailable_images += usize::from(asset_id.is_some());
                }
            }
        }
        if let Some(shadow) = shadow {
            let silhouette = decoded.as_ref().map(|(surface, fit)| Silhouette {
                size: (surface.width(), surface.height()),
                surface: Some(Arc::clone(surface)),
                opaque: opaque.unwrap_or_default(),
                fit: *fit,
            });
            let layer = self.shadows.paint_image_shadow(
                [x, y, w, h],
                &outline,
                silhouette.as_ref(),
                bounded,
                stroke,
                shadow,
                transform,
            )?;
            self.composite_shadow(layer, clip);
        }
        if let Some((source, fit)) = &decoded {
            self.pixmap.draw_pixmap(
                0,
                0,
                (**source).as_ref(),
                &PixmapPaint {
                    quality: FilterQuality::Bicubic,
                    ..PixmapPaint::default()
                },
                transform.pre_concat(*fit),
                mask.as_ref().or(clip),
            );
        }
        if let Some(stroke) = stroke {
            self.stroke_path(&outline, stroke, [x, y, w, h], transform, clip)?;
        }
        if let Some(mask) = mask {
            self.return_mask(mask);
        }
        Ok(())
    }

    fn composite_shadow(&mut self, layer: Option<ShadowLayer>, clip: Option<&Mask>) {
        if let Some(ShadowLayer { left, top, scratch }) = layer {
            self.pixmap.draw_pixmap(
                left as i32,
                top as i32,
                scratch.as_ref(),
                &PixmapPaint::default(),
                Transform::identity(),
                clip,
            );
        }
    }

    #[allow(clippy::too_many_arguments)]
    fn paint_placeholder(
        &mut self,
        x: f32,
        y: f32,
        w: f32,
        h: f32,
        label: Option<&str>,
        transform: Transform,
        clip: Option<&Mask>,
    ) -> Result<(), String> {
        let Ok(rect) = frame_rect(x, y, w, h) else {
            return Ok(());
        };
        let mut paint = Paint::default();
        paint.set_color(parse_color(PLACEHOLDER_STROKE)?);
        paint.anti_alias = true;
        let stroke = Stroke {
            width: 1.0,
            dash: StrokeDash::new(vec![5.0, 4.0], 0.0),
            ..Stroke::default()
        };
        self.pixmap.stroke_path(
            &PathBuilder::from_rect(rect),
            &paint,
            &stroke,
            transform,
            clip,
        );

        let (Some(label), Some(font)) = (label, self.resources.label_font) else {
            return Ok(());
        };
        font::paint_centered_label(
            self.pixmap,
            self.resources.fonts,
            self.glyphs,
            font,
            label,
            PLACEHOLDER_LABEL_PX,
            parse_color(PLACEHOLDER_LABEL)?,
            rect,
            transform,
            clip,
        )
    }

    fn stroke_path(
        &mut self,
        path: &Path,
        stroke: &SlideStroke,
        bounds: [f32; 4],
        transform: Transform,
        clip: Option<&Mask>,
    ) -> Result<(), String> {
        let pattern = stroke_dash_pattern(stroke).unwrap_or_default();
        let Some(paint) = stroke_paint(stroke, bounds)? else {
            return Ok(());
        };
        let (paint, stroke) = paint;
        stroke_visible_path(
            self.pixmap,
            path,
            &paint,
            &stroke,
            &pattern,
            transform,
            clip,
        )
    }

    fn decode(
        &mut self,
        asset_id: &str,
        effects: &[pptx_render::ImageEffect],
    ) -> Option<DecodedImage> {
        let bytes = self.resources.images.get(asset_id)?;
        let source = match self.asset_hashes.get(asset_id) {
            Some(source) => *source,
            None => {
                let source = source_hash(asset_id, bytes);
                self.asset_hashes.insert(asset_id.to_owned(), source);
                source
            }
        };
        self.images.decode_with_fonts(
            (source, effects_fingerprint(effects)),
            bytes,
            effects,
            &mut self.image_budget,
            Some(self.resources.fonts),
        )
    }
}

struct ShadowLayer {
    left: f32,
    top: f32,
    scratch: Pixmap,
}

#[derive(Default)]
struct ShadowPainter {
    scale: f32,
    surface: [f32; 2],
    shadow_pixels: u64,
    max_shadow_pixels: u64,
    max_dimension: u32,
}

impl ShadowPainter {
    /// A picture's shadow is the silhouette of its alpha, not of its frame.
    #[allow(clippy::too_many_arguments)]
    fn paint_image_shadow(
        &mut self,
        bounds: [f32; 4],
        outline: &Path,
        silhouette: Option<&Silhouette>,
        bounded: bool,
        stroke: Option<&SlideStroke>,
        shadow: &SlideShadow,
        transform: Transform,
    ) -> Result<Option<ShadowLayer>, String> {
        let color = parse_color(&shadow.color)?;
        let paths = shadow_geometry(shadow, outline, &[], stroke, bounds);
        if color.alpha() == 0.0
            || !paths
                .iter()
                .any(|part| (part.fill && silhouette.is_some()) || part.stroke.is_some())
        {
            return Ok(None);
        }
        let placed = placed_shadow(shadow, transform, self.scale);
        let Some(placed_bounds) = shadow_bounds(&paths, placed) else {
            return Ok(None);
        };
        let reach = shadow_reach(&paths, shadow, self.scale);
        self.paint_shadow_layer(
            placed_bounds,
            reach,
            shadow,
            color,
            placed,
            |scratch, local| {
                for part in &paths {
                    if part.fill
                        && let Some(silhouette) = silhouette
                    {
                        let mask = if bounded || !shadow.paths.is_empty() {
                            let mut mask = Mask::new(scratch.width(), scratch.height())
                                .ok_or("invalid shadow mask size".to_string())?;
                            if let Some((path, placed)) =
                                ooxml_raster::fill_geometry(&part.path, local)
                            {
                                mask.fill_path(&path, FillRule::Winding, true, placed);
                            }
                            Some(mask)
                        } else {
                            None
                        };
                        silhouette.paint(scratch, local, mask.as_ref());
                    }
                    if let Some(stroke) = part.stroke {
                        let pattern = stroke_dash_pattern(stroke).unwrap_or_default();
                        if let Some((paint, skia_stroke)) = stroke_paint(stroke, bounds)? {
                            stroke_visible_path(
                                scratch,
                                &part.path,
                                &paint,
                                &skia_stroke,
                                &pattern,
                                local,
                                None,
                            )?;
                            paint_line_ends(
                                scratch,
                                part.commands,
                                stroke,
                                bounds,
                                false,
                                local,
                                None,
                            )?;
                        }
                    }
                }
                Ok(())
            },
        )
    }

    #[allow(clippy::too_many_arguments)]
    fn paint_shadow(
        &mut self,
        x: f32,
        y: f32,
        w: f32,
        h: f32,
        path: &Path,
        commands: &[GeometryPathCommand],
        fill: Option<&SlidePaint>,
        stroke: Option<&SlideStroke>,
        shadow: &SlideShadow,
        is_connector: bool,
        transform: Transform,
    ) -> Result<Option<ShadowLayer>, String> {
        let color = parse_color(&shadow.color)?;
        let paths = shadow_geometry(shadow, path, commands, stroke, [x, y, w, h]);
        if color.alpha() == 0.0
            || !paths
                .iter()
                .any(|part| (part.fill && fill.is_some()) || part.stroke.is_some())
        {
            return Ok(None);
        }
        let placed = placed_shadow(shadow, transform, self.scale);
        let Some(bounds) = shadow_bounds(&paths, placed) else {
            return Ok(None);
        };
        let reach = shadow_reach(&paths, shadow, self.scale);
        self.paint_shadow_layer(bounds, reach, shadow, color, placed, |scratch, local| {
            for part in &paths {
                if part.fill
                    && let Some(fill) = fill
                {
                    let paint = shader_paint(fill, x, y, w, h)?;
                    ooxml_raster::fill_path(
                        &mut scratch.as_mut(),
                        &part.path,
                        &paint,
                        FillRule::Winding,
                        local,
                        None,
                    );
                }
                if let Some(stroke) = part.stroke
                    && let Some((paint, skia_stroke)) = stroke_paint(stroke, [x, y, w, h])?
                {
                    let pattern = stroke_dash_pattern(stroke).unwrap_or_default();
                    stroke_visible_path(
                        scratch,
                        &part.path,
                        &paint,
                        &skia_stroke,
                        &pattern,
                        local,
                        None,
                    )?;
                    paint_line_ends(
                        scratch,
                        part.commands,
                        stroke,
                        [x, y, w, h],
                        is_connector,
                        local,
                        None,
                    )?;
                }
            }
            Ok(())
        })
    }

    fn paint_shadow_layer(
        &mut self,
        bounds: Rect,
        reach: f32,
        shadow: &SlideShadow,
        color: Color,
        placed: Transform,
        draw: impl FnOnce(&mut Pixmap, Transform) -> Result<(), String>,
    ) -> Result<Option<ShadowLayer>, String> {
        let radius = blur::box_radius(shadow.blur * self.scale / 2.0);
        let margin = blur::spread(radius) as f32 + 1.0;
        let [surface_width, surface_height] = self.surface;
        let left = (bounds.left() - margin - reach).floor().max(-margin);
        let top = (bounds.top() - margin - reach).floor().max(-margin);
        let right = (bounds.right() + margin + reach)
            .ceil()
            .min(surface_width + margin);
        let bottom = (bounds.bottom() + margin + reach)
            .ceil()
            .min(surface_height + margin);
        if right <= left || bottom <= top {
            return Ok(None);
        }
        let (scratch_w, scratch_h) = ((right - left) as u32, (bottom - top) as u32);
        let pixels = u64::from(scratch_w) * u64::from(scratch_h);
        if scratch_w.max(scratch_h) > self.max_dimension
            || pixels > self.max_shadow_pixels - self.shadow_pixels
        {
            return Ok(None);
        }
        self.shadow_pixels += pixels;
        let Some(mut scratch) = Pixmap::new(scratch_w, scratch_h) else {
            return Ok(None);
        };
        draw(
            &mut scratch,
            Transform::from_translate(-left, -top).pre_concat(placed),
        )?;
        blur::shadow(&mut scratch, color, radius);
        Ok(Some(ShadowLayer { left, top, scratch }))
    }
}

/// [`image_fit`], with a photo stored a quarter turn off shown upright where its box asks for it.
fn photo_fit(
    size: (u32, u32),
    quarter_turn: Option<QuarterTurn>,
    crop: ImageCrop,
    destination: Rect,
) -> Transform {
    let upright = quarter_turn.and_then(|turn| {
        turn.upright(
            [
                destination.x(),
                destination.y(),
                destination.width(),
                destination.height(),
            ],
            [crop.left, crop.top, crop.right, crop.bottom],
        )
    });
    let Some(photo) = upright else {
        return image_fit(size, crop, destination);
    };
    let ([x, y, w, h], [left, top, right, bottom]) = (photo.rect, photo.crop);
    let Some(rect) = Rect::from_xywh(x, y, w, h) else {
        return image_fit(size, crop, destination);
    };
    let crop = ImageCrop {
        left,
        top,
        right,
        bottom,
    };
    let [a, b, c, d, e, f] = photo.matrix;
    Transform::from_row(a, b, c, d, e, f).pre_concat(image_fit(size, crop, rect))
}

fn is_opaque(rgba: &[u8]) -> bool {
    let (pixels, _) = rgba.as_chunks::<4>();
    pixels.iter().all(|pixel| pixel[3] == 255)
}

/// The part of a picture its shadow is cast by: its alpha.
#[derive(Clone)]
struct Silhouette {
    size: (u32, u32),
    /// `None` where every pixel is known to be opaque.
    surface: Option<Arc<Pixmap>>,
    /// Whether every pixel of the surface is opaque, looked for when the shadow is painted.
    opaque: Arc<OnceLock<bool>>,
    fit: Transform,
}

impl Silhouette {
    fn paint(&self, scratch: &mut Pixmap, transform: Transform, mask: Option<&Mask>) {
        let transform = transform.pre_concat(self.fit);
        let transparent = self
            .surface
            .as_ref()
            .filter(|surface| !*self.opaque.get_or_init(|| is_opaque(surface.data())));
        if let Some(surface) = transparent {
            let paint = PixmapPaint {
                quality: FilterQuality::Bicubic,
                ..PixmapPaint::default()
            };
            scratch.draw_pixmap(0, 0, (**surface).as_ref(), &paint, transform, mask);
        } else if let Some(whole) =
            Rect::from_xywh(0.0, 0.0, self.size.0 as f32, self.size.1 as f32)
        {
            // `draw_pixmap` covers its pixels without anti-aliasing too.
            let paint = Paint {
                anti_alias: false,
                ..Paint::default()
            };
            scratch.fill_rect(whole, &paint, transform, mask);
        }
    }
}

fn image_fit((width, height): (u32, u32), crop: ImageCrop, destination: Rect) -> Transform {
    let (kept_x, kept_y) = crop.kept();
    Transform::from_row(
        destination.width() / (width as f32 * kept_x),
        0.0,
        0.0,
        destination.height() / (height as f32 * kept_y),
        destination.x() - crop.left * destination.width() / kept_x,
        destination.y() - crop.top * destination.height() / kept_y,
    )
}

/// Pixels a tiled fill may materialise; a larger frame is filled at a coarser
/// resolution rather than refused.
const MAX_TILED_PIXELS: f32 = 8_388_608.0;

struct TileSize {
    width: f32,
    height: f32,
    resolution: f32,
}

fn tile_size(w: f32, h: f32, scale: f32) -> Option<TileSize> {
    if ![w, h, scale].iter().all(|v| v.is_finite() && *v > 0.0) {
        return None;
    }
    let resolution = scale.min((MAX_TILED_PIXELS / (w * h)).sqrt());
    Some(TileSize {
        width: (w * resolution).ceil().max(1.0),
        height: (h * resolution).ceil().max(1.0),
        resolution,
    })
}

/// `a:tile` over a `w`-by-`h` frame, cropped by `a:srcRect` first, as one
/// surface the stretched-picture path can draw, clip and shadow unchanged. The
/// tile repeats at the source's `intrinsic` size, whatever it was rasterised at.
fn tiled_fill(
    source: &Pixmap,
    intrinsic: (f32, f32),
    crop: ImageCrop,
    tile: ImageTile,
    size: TileSize,
) -> Option<Pixmap> {
    let TileSize {
        width,
        height,
        resolution,
    } = size;
    let usable = |value: f32| value.is_finite() && value > 0.0;
    if !(usable(tile.scale_x) && usable(tile.scale_y) && usable(intrinsic.0) && usable(intrinsic.1))
    {
        return None;
    }
    let fraction = |value: f32| {
        if value.is_finite() {
            value.clamp(0.0, 1.0)
        } else {
            0.0
        }
    };
    let (source_w, source_h) = (source.width() as f32, source.height() as f32);
    let left = (fraction(crop.left) * source_w).round();
    let top = (fraction(crop.top) * source_h).round();
    let right = source_w - (fraction(crop.right) * source_w).round();
    let bottom = source_h - (fraction(crop.bottom) * source_h).round();
    let cropped = if crop.is_whole() {
        None
    } else {
        let rect = IntRect::from_ltrb(left as i32, top as i32, right as i32, bottom as i32)?;
        Some(source.clone_rect(rect)?)
    };
    let tile_source = cropped.as_ref().unwrap_or(source);
    let mut surface = Pixmap::new(width as u32, height as u32)?;
    let shader = Pattern::new(
        tile_source.as_ref(),
        SpreadMode::Repeat,
        FilterQuality::Bicubic,
        1.0,
        Transform::from_scale(
            tile.scale_x * resolution * intrinsic.0 / source_w,
            tile.scale_y * resolution * intrinsic.1 / source_h,
        ),
    );
    surface.fill_rect(
        Rect::from_xywh(0.0, 0.0, width, height)?,
        &Paint {
            shader,
            ..Paint::default()
        },
        Transform::identity(),
        None,
    );
    Some(surface)
}

/// Where a shadow's copy of the source lands: scaled about the surface origin,
/// then offset. `algn` is already folded into `dx`/`dy`.
fn placed_shadow(shadow: &SlideShadow, transform: Transform, scale: f32) -> Transform {
    Transform::from_translate(shadow.dx * scale, shadow.dy * scale)
        .pre_concat(Transform::from_scale(shadow.scale_x, shadow.scale_y))
        .pre_concat(transform)
}

/// The rotate-and-flip a primitive applies about its own centre, matching
/// `applyTransform` in the canvas backend.
fn local_transform(primitive: &Primitive) -> Transform {
    let (x, y, w, h, transform) = match primitive {
        Primitive::Shape {
            x,
            y,
            w,
            h,
            transform,
            ..
        }
        | Primitive::Image {
            x,
            y,
            w,
            h,
            transform,
            ..
        }
        | Primitive::TextBox {
            x,
            y,
            w,
            h,
            transform,
            ..
        }
        | Primitive::Placeholder {
            x,
            y,
            w,
            h,
            transform,
            ..
        }
        | Primitive::Chart {
            x,
            y,
            w,
            h,
            transform,
            ..
        }
        | Primitive::Table {
            x,
            y,
            w,
            h,
            transform,
            ..
        } => (*x, *y, *w, *h, transform),
    };
    if transform.is_identity() {
        return Transform::identity();
    }
    let SlideTransform {
        rotation_deg,
        flip_h,
        flip_v,
    } = *transform;
    let center_x = x + w / 2.0;
    let center_y = y + h / 2.0;
    Transform::from_translate(center_x, center_y)
        .pre_concat(Transform::from_rotate(rotation_deg))
        .pre_concat(Transform::from_scale(
            if flip_h { -1.0 } else { 1.0 },
            if flip_v { -1.0 } else { 1.0 },
        ))
        .pre_concat(Transform::from_translate(-center_x, -center_y))
}

fn frame_rect(x: f32, y: f32, w: f32, h: f32) -> Result<Rect, String> {
    Rect::from_xywh(x, y, w, h).ok_or_else(|| format!("invalid rectangle {x},{y} {w}x{h}"))
}

/// Geometry commands are fractions of the primitive's box, so each coordinate
/// scales by the box before it is placed — the same mapping `buildPath` does in
/// the canvas backend.
fn geometry_path(commands: &[GeometryPathCommand], x: f32, y: f32, w: f32, h: f32) -> Option<Path> {
    ooxml_raster::path_from_commands(commands, |px, py| (x + px as f32 * w, y + py as f32 * h))
}

fn shader_paint(
    paint: &SlidePaint,
    x: f32,
    y: f32,
    w: f32,
    h: f32,
) -> Result<Paint<'static>, String> {
    match paint {
        SlidePaint::Solid { color } => {
            let mut solid = Paint::default();
            solid.set_color(parse_color(color)?);
            solid.anti_alias = true;
            Ok(solid)
        }
        SlidePaint::Gradient {
            gradient_type,
            angle_deg,
            stops,
        } => gradient_paint(*gradient_type, *angle_deg, stops, x, y, w, h),
    }
}

/// Gradient geometry matches the canvas backend: both kinds reach the corner of
/// the box, so raster and browser place the same stops.
fn gradient_paint(
    gradient_type: GradientType,
    angle_deg: Option<f32>,
    stops: &[pptx_render::GradientStop],
    x: f32,
    y: f32,
    w: f32,
    h: f32,
) -> Result<Paint<'static>, String> {
    let mut colors = Vec::with_capacity(stops.len());
    for stop in stops {
        colors.push((stop.position.clamp(0.0, 1.0), parse_color(&stop.color)?));
    }
    colors.sort_by(|left, right| {
        left.0
            .partial_cmp(&right.0)
            .unwrap_or_else(|| left.0.total_cmp(&right.0))
    });
    let Some((_, first)) = colors.first().copied() else {
        return Err("gradient has no stops".to_string());
    };
    if colors.len() == 1 {
        let mut solid = Paint::default();
        solid.set_color(first);
        solid.anti_alias = true;
        return Ok(solid);
    }
    let converted = colors
        .into_iter()
        .map(|(position, color)| GradientStop::new(position, color))
        .collect::<Vec<_>>();

    let center_x = x + w / 2.0;
    let center_y = y + h / 2.0;
    let radius = w.hypot(h) / 2.0;
    let shader = match gradient_type {
        GradientType::Linear => {
            let radians = angle_deg.unwrap_or(0.0).to_radians();
            LinearGradient::new(
                Point::from_xy(
                    center_x - radians.cos() * radius,
                    center_y - radians.sin() * radius,
                ),
                Point::from_xy(
                    center_x + radians.cos() * radius,
                    center_y + radians.sin() * radius,
                ),
                converted,
                SpreadMode::Pad,
                Transform::identity(),
            )
        }
        GradientType::Radial | GradientType::Rectangular | GradientType::Path => {
            let center = Point::from_xy(center_x, center_y);
            RadialGradient::new(
                center,
                0.0,
                center,
                radius,
                converted,
                SpreadMode::Pad,
                Transform::identity(),
            )
        }
    }
    .ok_or_else(|| "invalid gradient".to_string())?;
    Ok(Paint {
        shader,
        anti_alias: true,
        ..Paint::default()
    })
}

fn stroke_visible_path(
    target: &mut Pixmap,
    path: &Path,
    paint: &Paint<'_>,
    stroke: &Stroke,
    pattern: &[f32],
    transform: Transform,
    clip: Option<&Mask>,
) -> Result<(), String> {
    if stroke.dash.is_some() && !pattern.is_empty() {
        const MAX_DASH_SEGMENTS: f64 = 1_000_000.0;
        let period = f64::from(pattern.iter().sum::<f32>());
        let cost = |path: &Path| (f64::from(stroke_path_length(path)) / period).ceil();
        let fragments = clip_dashed_polyline(
            path,
            stroke,
            transform,
            (target.width(), target.height()),
            period,
        );
        let segments = match &fragments {
            Some(fragments) => fragments.iter().map(|(path, _)| cost(path)).sum(),
            None => cost(path),
        };
        if !segments.is_finite() || segments > MAX_DASH_SEGMENTS {
            return Err("dashed stroke exceeds raster path budget".to_owned());
        }
        if let Some(fragments) = fragments {
            if let Some(outline) = clipped_dash_outline(fragments, pattern, stroke, transform) {
                target.fill_path(&outline, paint, FillRule::Winding, transform, clip);
            }
            return Ok(());
        }
    }
    ooxml_raster::stroke_path(&mut target.as_mut(), path, paint, stroke, transform, clip);
    Ok(())
}

/// ECMA-376 preset dash lengths, mirrored in the canvas backend.
fn stroke_dash_pattern(stroke: &SlideStroke) -> Option<Vec<f32>> {
    let w = stroke.width;
    let units: &[f32] = match stroke.dash_style.as_deref() {
        Some("solid") => return None,
        Some("sysDot") => &[1.0, 1.0],
        Some("dot") => &[1.0, 3.0],
        Some("sysDash") => &[3.0, 1.0],
        Some("dash") => &[4.0, 3.0],
        Some("lgDash") => &[8.0, 3.0],
        Some("sysDashDot") => &[3.0, 1.0, 1.0, 1.0],
        Some("dashDot") => &[4.0, 3.0, 1.0, 3.0],
        Some("lgDashDot") => &[8.0, 3.0, 1.0, 3.0],
        Some("dashDotDot" | "sysDashDotDot") => &[3.0, 1.0, 1.0, 1.0, 1.0, 1.0],
        Some("lgDashDotDot") => &[8.0, 3.0, 1.0, 3.0, 1.0, 3.0],
        _ if stroke.dashed => return Some(vec![3.0_f32.max(w * 2.0), 2.0_f32.max(w)]),
        _ => return None,
    };
    Some(units.iter().map(|unit| (unit * w).max(1.0)).collect())
}

fn stroke_dash(stroke: &SlideStroke) -> Option<StrokeDash> {
    stroke_dash_pattern(stroke).and_then(|pattern| StrokeDash::new(pattern, 0.0))
}

fn stroke_paint_shader(
    stroke: &SlideStroke,
    [x, y, w, h]: [f32; 4],
) -> Result<Paint<'static>, String> {
    if let Some(paint) = &stroke.paint {
        shader_paint(paint, x, y, w, h)
    } else {
        let mut paint = Paint::default();
        paint.set_color(parse_color(&stroke.color)?);
        paint.anti_alias = true;
        Ok(paint)
    }
}

fn stroke_paint(
    stroke: &SlideStroke,
    bounds: [f32; 4],
) -> Result<Option<(Paint<'static>, Stroke)>, String> {
    if !stroke.width.is_finite() || stroke.width <= 0.0 {
        return Ok(None);
    }
    let paint = stroke_paint_shader(stroke, bounds)?;
    Ok(Some((
        paint,
        Stroke {
            width: stroke.width,
            dash: stroke_dash(stroke),
            line_join: match stroke.join.as_deref() {
                Some("round") => tiny_skia::LineJoin::Round,
                Some("bevel") => tiny_skia::LineJoin::Bevel,
                _ => tiny_skia::LineJoin::Miter,
            },
            ..Stroke::default()
        },
    )))
}

fn paint_line_ends(
    pixmap: &mut Pixmap,
    commands: &[GeometryPathCommand],
    stroke: &SlideStroke,
    bounds: [f32; 4],
    is_connector: bool,
    transform: Transform,
    clip: Option<&Mask>,
) -> Result<(), String> {
    let ends = line_ends(commands, stroke, bounds);
    if ends.is_empty() {
        return Ok(());
    }
    let paint = stroke_paint_shader(stroke, bounds)?;
    let shape_space_oval = is_connector && !matches!(paint.shader, Shader::SolidColor(_));
    let (mut target, rule) = (pixmap.as_mut(), FillRule::Winding);
    for end in ends {
        match end {
            LineEnd::Polygon(points) => {
                let mut builder = PathBuilder::new();
                for (i, (x, y)) in points.into_iter().enumerate() {
                    if i == 0 {
                        builder.move_to(x, y);
                    } else {
                        builder.line_to(x, y);
                    }
                }
                builder.close();
                if let Some(path) = builder.finish() {
                    ooxml_raster::fill_path(&mut target, &path, &paint, rule, transform, clip);
                }
            }
            LineEnd::Arrow([a, b, c]) => {
                let mut builder = PathBuilder::new();
                builder.move_to(a.0, a.1);
                builder.line_to(b.0, b.1);
                builder.line_to(c.0, c.1);
                if let Some(path) = builder.finish() {
                    let open = Stroke {
                        width: stroke.width,
                        line_join: tiny_skia::LineJoin::Miter,
                        ..Stroke::default()
                    };
                    ooxml_raster::stroke_path(&mut target, &path, &paint, &open, transform, clip);
                }
            }
            LineEnd::Oval {
                center: (tx, ty),
                radii: (rx, half),
                angle,
            } => {
                if let Some(circle) = PathBuilder::from_circle(0.0, 0.0, 1.0) {
                    let ellipse_base = if shape_space_oval {
                        Transform::identity()
                    } else {
                        transform
                    };
                    let ellipse_transform = ellipse_base
                        .pre_concat(Transform::from_translate(tx, ty))
                        .pre_concat(Transform::from_rotate(angle))
                        .pre_concat(Transform::from_scale(rx, half));
                    if shape_space_oval {
                        if let Some(ellipse) = circle.transform(ellipse_transform) {
                            ooxml_raster::fill_path(
                                &mut target,
                                &ellipse,
                                &paint,
                                rule,
                                transform,
                                clip,
                            );
                        }
                    } else {
                        ooxml_raster::fill_path(
                            &mut target,
                            &circle,
                            &paint,
                            rule,
                            ellipse_transform,
                            clip,
                        );
                    }
                }
            }
        }
    }
    Ok(())
}

/// Decoded assets shared across the slides of one render job, keyed by asset
/// identity and effects; each entry paints once rather than once per reference.
pub struct ImageCache {
    decoded: HashMap<ImageKey, DecodedImage>,
    order: VecDeque<ImageKey>,
    retained: u64,
    cap: u64,
    metafiles: pptx_edit::MetafileSvgCache,
    fontdb: Option<(u64, usize, Arc<svg::usvg::fontdb::Database>)>,
}

type ImageKey = (u64, u64);

/// A decoded picture and the size in CSS px its pixels span: a raster's own
/// pixel size, or an SVG's intrinsic size however far it was supersampled.
#[derive(Clone)]
struct DecodedImage {
    pixmap: Arc<Pixmap>,
    intrinsic: (f32, f32),
    quarter_turn: Option<QuarterTurn>,
    /// See [`Silhouette::opaque`].
    opaque: Arc<OnceLock<bool>>,
}

impl Default for ImageCache {
    fn default() -> Self {
        Self {
            decoded: HashMap::new(),
            order: VecDeque::new(),
            retained: 0,
            cap: MAX_CACHED_IMAGE_BYTES,
            metafiles: Default::default(),
            fontdb: None,
        }
    }
}

impl ImageCache {
    /// The pixmap for `key`, or `None` for content this backend will not draw.
    /// A miss decodes through `budget` once; failures are not retained.
    #[cfg(test)]
    fn decode(
        &mut self,
        key: ImageKey,
        bytes: &[u8],
        effects: &[pptx_render::ImageEffect],
        budget: &mut ImageBudget,
    ) -> Option<DecodedImage> {
        self.decode_with_fonts(key, bytes, effects, budget, None)
    }

    fn decode_with_fonts(
        &mut self,
        key: ImageKey,
        bytes: &[u8],
        effects: &[pptx_render::ImageEffect],
        budget: &mut ImageBudget,
        fonts: Option<&FontStore>,
    ) -> Option<DecodedImage> {
        let metafile = ooxml_metafile::is_metafile(bytes);
        let source = key.0;
        let key = if metafile {
            metafile_key(key, fonts)
        } else {
            key
        };
        if let Some(image) = self.decoded.get(&key) {
            return Some(image.clone());
        }
        let image = if metafile {
            let (data, size, intrinsic) =
                self.metafile_pixels(&source.to_string(), bytes, budget, fonts)?;
            decoded_image(data, size, intrinsic, effects)?
        } else if let Some(image) = budget.decode(bytes, effects) {
            image
        } else {
            return self.decode_smaller(key, bytes, effects, budget);
        };
        self.remember(key, image.clone());
        Some(image)
    }

    /// A JPEG or PNG the slide has no room left for as it is, under a key of its
    /// own: the next slide may have room for the whole one.
    fn decode_smaller(
        &mut self,
        (source, effects_key): ImageKey,
        bytes: &[u8],
        effects: &[pptx_render::ImageEffect],
        budget: &mut ImageBudget,
    ) -> Option<DecodedImage> {
        if !budget.full {
            return None;
        }
        let key = (!source, effects_key);
        if let Some(image) = self.decoded.get(&key) {
            return Some(image.clone());
        }
        let image = budget.decode_smaller(bytes, effects)?;
        self.remember(key, image.clone());
        Some(image)
    }

    fn metafile_pixels(
        &mut self,
        id: &str,
        bytes: &[u8],
        budget: &mut ImageBudget,
        fonts: Option<&FontStore>,
    ) -> Option<(Vec<u8>, IntSize, (f32, f32))> {
        let svg = self.metafiles.resolve(id, bytes)?;
        let fontdb = if svg::has_text_element(&svg) {
            fonts.map(|fonts| self.fontdb_for(fonts))
        } else {
            None
        };
        let work_left = MAX_SLIDE_SVG_WORK.saturating_sub(budget.work);
        let image =
            svg::parse_metafile_within(&svg, budget.svg_pixels(), work_left, fontdb).ok()?;
        budget.render_svg(image)
    }

    fn fontdb_for(&mut self, fonts: &FontStore) -> Arc<svg::usvg::fontdb::Database> {
        let generation = (fonts.id(), fonts.font_count());
        if let Some((id, count, fontdb)) = &self.fontdb
            && (*id, *count) == generation
        {
            return Arc::clone(fontdb);
        }
        let fontdb = svg::metafile_fontdb(fonts);
        self.fontdb = Some((generation.0, generation.1, Arc::clone(&fontdb)));
        fontdb
    }

    /// Keeps a decode while the cache has room; oldest insertions evict first.
    fn remember(&mut self, key: ImageKey, image: DecodedImage) {
        let cost = image.pixmap.data().len() as u64;
        while self.retained + cost > self.cap {
            let Some(oldest) = self.order.pop_front() else {
                return;
            };
            if let Some(evicted) = self.decoded.remove(&oldest) {
                self.retained -= evicted.pixmap.data().len() as u64;
            }
        }
        self.retained += cost;
        self.order.push_back(key);
        self.decoded.insert(key, image);
    }
}

fn font_generation(fonts: Option<&FontStore>) -> (u64, usize) {
    fonts.map_or((0, 0), |fonts| (fonts.id(), fonts.font_count()))
}

fn metafile_key(key: ImageKey, fonts: Option<&FontStore>) -> ImageKey {
    let (id, count) = font_generation(fonts);
    let mut hasher = DefaultHasher::new();
    key.0.hash(&mut hasher);
    id.hash(&mut hasher);
    count.hash(&mut hasher);
    (hasher.finish(), key.1)
}

/// An asset id plus its encoded bytes identify a decode: an id that starts
/// resolving to new content gets a new entry.
fn source_hash(asset_id: &str, bytes: &[u8]) -> u64 {
    let mut hasher = DefaultHasher::new();
    asset_id.hash(&mut hasher);
    bytes.hash(&mut hasher);
    hasher.finish()
}

#[cfg(test)]
fn image_key(asset_id: &str, bytes: &[u8], effects: &[pptx_render::ImageEffect]) -> ImageKey {
    (source_hash(asset_id, bytes), effects_fingerprint(effects))
}

fn effects_fingerprint(effects: &[pptx_render::ImageEffect]) -> u64 {
    let mut hasher = DefaultHasher::new();
    for effect in effects {
        std::mem::discriminant(effect).hash(&mut hasher);
        match effect {
            pptx_render::ImageEffect::BiLevel { threshold } => {
                threshold.to_bits().hash(&mut hasher);
            }
            pptx_render::ImageEffect::Grayscale => {}
            pptx_render::ImageEffect::Alpha { amount } => {
                amount.to_bits().hash(&mut hasher);
            }
            pptx_render::ImageEffect::Luminance {
                brightness,
                contrast,
            } => {
                brightness.to_bits().hash(&mut hasher);
                contrast.to_bits().hash(&mut hasher);
            }
            pptx_render::ImageEffect::Duotone { shadow, highlight } => {
                shadow.hash(&mut hasher);
                highlight.hash(&mut hasher);
            }
            pptx_render::ImageEffect::ColorChange {
                from,
                to,
                use_alpha,
            } => {
                from.hash(&mut hasher);
                to.hash(&mut hasher);
                use_alpha.hash(&mut hasher);
            }
        }
    }
    hasher.finish()
}

/// One slide's decode budget: what its fresh decodes may still cost.
#[derive(Default)]
struct ImageBudget {
    pixels: u64,
    reduced: u64,
    bytes: u64,
    work: u64,
    output_limit: Option<u64>,
    /// The last picture was left out only for want of room.
    full: bool,
}

/// Decoder limits holding one image to what the slide may still spend on
/// it, so a frame larger than the declared size fails against the budget
/// left instead of the default limit.
fn decoder_limits(
    declared_width: u32,
    declared_height: u32,
    cost: u64,
    spent_bytes: u64,
) -> image::Limits {
    let mut limits = image::Limits::default();
    limits.max_image_width = Some(declared_width);
    limits.max_image_height = Some(declared_height);
    limits.max_alloc = Some(
        MAX_IMAGE_BYTES
            .saturating_sub(cost)
            .min(MAX_SLIDE_IMAGE_BYTES.saturating_sub(spent_bytes)),
    );
    limits
}

impl ImageBudget {
    /// Decoded pixels, or `None` for content this backend will not draw: bytes
    /// it cannot decode, an image past [`MAX_IMAGE_PIXELS`], or one the slide
    /// has no budget left for.
    fn decode(
        &mut self,
        bytes: &[u8],
        effects: &[pptx_render::ImageEffect],
    ) -> Option<DecodedImage> {
        self.full = false;
        let (data, size, intrinsic) = self.source_pixels(bytes)?;
        Some(DecodedImage {
            quarter_turn: QuarterTurn::read(bytes),
            ..decoded_image(data, size, intrinsic, effects)?
        })
    }

    /// The same from a JPEG or PNG kept at fewer pixels, which still spans the
    /// size it has in its file.
    fn decode_smaller(
        &mut self,
        bytes: &[u8],
        effects: &[pptx_render::ImageEffect],
    ) -> Option<DecodedImage> {
        let closed = ooxml_raster::png_with_end(bytes);
        let (width, height) = ooxml_raster::downscale::declared_size(&closed)?;
        let (data, kept_width, kept_height) = ooxml_raster::downscale::decode_for_full_page(
            &closed,
            MAX_IMAGE_BYTES,
            &mut self.reduced,
            &mut self.bytes,
            MAX_SLIDE_IMAGE_BYTES,
        )?;
        let size = IntSize::from_wh(kept_width, kept_height)?;
        Some(DecodedImage {
            quarter_turn: QuarterTurn::read(bytes),
            ..decoded_image(data, size, (width as f32, height as f32), effects)?
        })
    }

    fn source_pixels(&mut self, bytes: &[u8]) -> Option<(Vec<u8>, IntSize, (f32, f32))> {
        if svg::looks_like_svg(bytes) {
            self.rasterize_svg(bytes)
        } else {
            let (data, size) = self.decode_raster(bytes)?;
            let (width, height) = ooxml_raster::downscale::declared_size(bytes)
                .filter(|(width, height)| u64::from(*width) * u64::from(*height) > MAX_IMAGE_PIXELS)
                .unwrap_or((size.width(), size.height()));
            Some((data, size, (width as f32, height as f32)))
        }
    }

    /// Straight-alpha RGBA from any format `image` identifies.
    fn decode_raster(&mut self, bytes: &[u8]) -> Option<(Vec<u8>, IntSize)> {
        use image::ImageDecoder as _;

        let bytes = ooxml_raster::png_with_end(bytes);
        let reader = image::ImageReader::new(Cursor::new(bytes.as_ref()))
            .with_guessed_format()
            .ok()?;
        let tiff = reader.format() == Some(image::ImageFormat::Tiff);
        if tiff && ooxml_drawingml::media::tiff_bounded_pixels(&bytes).is_none() {
            return None;
        }
        let mut decoder = match reader.into_decoder() {
            Ok(decoder) => decoder,
            Err(_) if tiff => return self.transcode_tiff(&bytes),
            Err(_) => return None,
        };
        let (declared_width, declared_height) = decoder.dimensions();
        let declared = u64::from(declared_width) * u64::from(declared_height);
        if declared > MAX_IMAGE_PIXELS {
            return self.decode_reduced(&bytes, declared_width, declared_height);
        }
        self.admit(&mut decoder)?;
        let decoded = image::DynamicImage::from_decoder(decoder).ok()?;
        let size = IntSize::from_wh(decoded.width(), decoded.height())?;
        Some((decoded.into_rgba8().into_raw(), size))
    }

    /// Charges the slide for what `decoder` declares, before any pixels decode.
    fn admit(&mut self, decoder: &mut impl image::ImageDecoder) -> Option<()> {
        let (width, height) = decoder.dimensions();
        let pixels = u64::from(width) * u64::from(height);
        let cost = decoder
            .total_bytes()
            .saturating_add(pixels.saturating_mul(4));
        if self.charge(pixels, cost).is_none() {
            self.full = cost <= MAX_IMAGE_BYTES;
            return None;
        }
        let limits = decoder_limits(width, height, cost, self.bytes);
        decoder.set_limits(limits).ok()
    }

    /// A TIFF `image` cannot open, such as CMYK with alpha, through the decoder
    /// the canvas engine uses. The slide is charged before any pixels decode.
    fn transcode_tiff(&mut self, bytes: &[u8]) -> Option<(Vec<u8>, IntSize)> {
        let (pixels, cost) = ooxml_drawingml::media::tiff_transcode_cost(bytes)?;
        self.charge(pixels, cost)?;
        let png = ooxml_drawingml::media::decode_tiff_png(bytes).ok()?;
        let rgba = image::load_from_memory_with_format(&png, image::ImageFormat::Png)
            .ok()?
            .into_rgba8();
        let size = IntSize::from_wh(rgba.width(), rgba.height())?;
        Some((rgba.into_raw(), size))
    }

    /// A JPEG or PNG past [`MAX_IMAGE_PIXELS`], decoded at a reduced size, or
    /// `None` when no reduction fits. The slide is charged the source pixels the
    /// decode reads, beside those of the pictures it decodes whole, and the
    /// bytes it keeps, before it allocates.
    fn decode_reduced(
        &mut self,
        bytes: &[u8],
        width: u32,
        height: u32,
    ) -> Option<(Vec<u8>, IntSize)> {
        let (pixels, cost) =
            ooxml_raster::downscale::reduced_cost(bytes, width, height, MAX_IMAGE_PIXELS)?;
        let (w, h) = ooxml_raster::downscale::reduced_size(width, height, MAX_IMAGE_PIXELS)?;
        let kept = u64::from(w) * u64::from(h);
        if self.output_limit.is_some_and(|limit| kept > limit)
            || self.reduced + pixels > ooxml_raster::downscale::MAX_PAGE_REDUCED_PIXELS
            || cost > MAX_IMAGE_BYTES
        {
            return None;
        }
        if self.bytes + kept * 4 > MAX_SLIDE_IMAGE_BYTES {
            self.full = true;
            return None;
        }
        self.reduced += pixels;
        self.bytes += kept * 4;
        let (data, width, height) =
            ooxml_raster::downscale::decode_reduced(bytes, MAX_IMAGE_PIXELS)?;
        Some((data, IntSize::from_wh(width, height)?))
    }

    /// The same, from an SVG the sandbox accepts, with its intrinsic size,
    /// supersampled only as far as the budget left allows. The charge covers
    /// the raster and every layer the render stacks on it. A refusal is an
    /// undecodable image like any other, and carries nothing from the document.
    fn rasterize_svg(&mut self, bytes: &[u8]) -> Option<(Vec<u8>, IntSize, (f32, f32))> {
        let work_left = MAX_SLIDE_SVG_WORK.saturating_sub(self.work);
        let image = svg::parse_within_work(bytes, self.svg_pixels(), work_left).ok()?;
        self.render_svg(image)
    }

    fn svg_pixels(&self) -> u64 {
        MAX_SLIDE_IMAGE_PIXELS
            .saturating_sub(self.pixels)
            .min(MAX_SLIDE_IMAGE_BYTES.saturating_sub(self.bytes) / 8)
            .min(MAX_IMAGE_PIXELS)
            .min(self.output_limit.unwrap_or(u64::MAX))
    }

    fn render_svg(&mut self, image: svg::SvgImage) -> Option<(Vec<u8>, IntSize, (f32, f32))> {
        let pixels = image.pixels();
        self.charge(pixels, pixels.saturating_mul(8))?;
        self.work += image.work();
        let (data, size) = image.render().ok()?;
        Some((data, size, image.intrinsic()))
    }

    /// Charges a decode before it allocates, so a stream that fails late still
    /// costs what it claimed.
    fn charge(&mut self, pixels: u64, bytes: u64) -> Option<()> {
        if self.output_limit.is_some_and(|limit| pixels > limit) {
            return None;
        }
        if pixels > MAX_IMAGE_PIXELS || self.pixels + pixels > MAX_SLIDE_IMAGE_PIXELS {
            return None;
        }
        if bytes > MAX_IMAGE_BYTES || self.bytes + bytes > MAX_SLIDE_IMAGE_BYTES {
            return None;
        }
        self.pixels += pixels;
        self.bytes += bytes;
        Some(())
    }
}

fn decoded_image(
    mut data: Vec<u8>,
    size: IntSize,
    intrinsic: (f32, f32),
    effects: &[pptx_render::ImageEffect],
) -> Option<DecodedImage> {
    pptx_render::apply_image_effects(&mut data, effects);
    ooxml_raster::premultiply_rgba(&mut data);
    Some(DecodedImage {
        opaque: Arc::default(),
        pixmap: Arc::new(Pixmap::from_vec(data, size)?),
        intrinsic,
        quarter_turn: None,
    })
}

/// Colors arrive resolved to `#rrggbb` by the layout pass; the longer CSS forms
/// are accepted so a hand-built display list reads the same as the canvas one.
pub(crate) fn parse_color(value: &str) -> Result<Color, String> {
    if value.eq_ignore_ascii_case("transparent") {
        return Ok(Color::TRANSPARENT);
    }
    if let Some(hex) = value.strip_prefix('#') {
        return ooxml_raster::parse_hex_color(hex).ok_or_else(|| format!("bad color: {value}"));
    }
    Err(format!("bad color: {value}"))
}

#[cfg(test)]
mod tests {
    use super::*;
    use tiny_skia::ColorU8;

    /// The pixels themselves, drawn as for a picture with transparency, are the judge.
    #[test]
    fn an_opaque_picture_casts_the_shadow_of_its_pixels() {
        let picture = |width, height| {
            let mut picture = Pixmap::new(width, height).unwrap();
            for (index, pixel) in picture.pixels_mut().iter_mut().enumerate() {
                let value = (index * 37) as u8;
                *pixel = ColorU8::from_rgba(value, !value, 120, 255).premultiply();
            }
            Arc::new(picture)
        };
        let turned = |degrees| Transform::from_rotate_at(degrees, 100.0, 80.0);
        let transforms = [
            Transform::identity(),
            Transform::from_translate(3.4, -7.6),
            Transform::from_scale(1.37, 0.81),
            turned(30.0),
            turned(90.0),
            turned(212.5),
            turned(15.0).pre_concat(Transform::from_row(-1.0, 0.0, 0.0, 1.0, 200.0, 0.0)),
            Transform::from_row(1.0, 0.2, -0.3, 0.9, 11.3, 4.7),
        ];
        let crops = [
            ImageCrop::default(),
            ImageCrop {
                left: 0.25,
                bottom: 0.4,
                ..ImageCrop::default()
            },
        ];
        let stroke = SlideStroke {
            join: None,
            color: "#ff000060".to_owned(),
            width: 5.0,
            dashed: true,
            dash_style: None,
            head_end: None,
            tail_end: None,
            paint: None,
        };
        let mut photo = include_bytes!("../../ooxml-raster/tests/fixtures/quarters.jpg").to_vec();
        photo[30] = 6;
        let upright = QuarterTurn::read(&photo);
        assert!(upright.is_some());
        let mut compared = 0;
        for (bounds, quarter_turn) in [
            ([40.25, 30.5, 121.3, 77.9], None),
            ([60.25, 20.5, 77.9, 121.3], upright),
        ] {
            let [x, y, w, h] = bounds;
            let frame = frame_rect(x, y, w, h).unwrap();
            let triangle = {
                let mut path = PathBuilder::new();
                path.move_to(x, y);
                path.line_to(x + w, y + h / 3.0);
                path.line_to(x + w / 4.0, y + h);
                path.close();
                path.finish().unwrap()
            };
            for size in [(1, 1), (7, 5), (64, 41), (640, 360)] {
                let surface = picture(size.0, size.1);
                for (transform, crop) in transforms
                    .iter()
                    .flat_map(|transform| crops.map(|crop| (*transform, crop)))
                {
                    let fit = photo_fit(size, quarter_turn, crop, frame);
                    assert_eq!(fit != image_fit(size, crop, frame), quarter_turn.is_some());
                    let [own, judge] =
                        [OnceLock::new(), OnceLock::from(false)].map(|opaque| Silhouette {
                            size,
                            surface: Some(Arc::clone(&surface)),
                            opaque: Arc::new(opaque),
                            fit,
                        });
                    for (outline, bounded) in [
                        (PathBuilder::from_rect(frame), !crop.is_whole()),
                        (triangle.clone(), true),
                    ] {
                        for (blur, color, stroke) in [
                            (0.0, "#102030", None),
                            (0.0, "#102030", Some(&stroke)),
                            (5.0, "#10203080", None),
                        ] {
                            let shadow = SlideShadow {
                                paths: Vec::new(),
                                color: color.into(),
                                blur,
                                dx: 4.5,
                                dy: -2.0,
                                scale_x: 1.1,
                                scale_y: 1.0,
                            };
                            let [own, judge] = [&own, &judge].map(|silhouette| {
                                let mut painter = ShadowPainter {
                                    scale: 1.0,
                                    surface: [320.0, 240.0],
                                    shadow_pixels: 0,
                                    max_shadow_pixels: 1 << 24,
                                    max_dimension: 4_096,
                                };
                                painter
                                    .paint_image_shadow(
                                        bounds,
                                        &outline,
                                        Some(silhouette),
                                        bounded,
                                        stroke,
                                        &shadow,
                                        transform,
                                    )
                                    .unwrap()
                                    .unwrap()
                            });
                            assert_eq!((own.left, own.top), (judge.left, judge.top));
                            assert!(
                                own.scratch.data() == judge.scratch.data(),
                                "{size:?} {transform:?} {crop:?} {bounded} {blur}"
                            );
                            assert!(own.scratch.pixels().iter().any(|pixel| pixel.alpha() > 0));
                            compared += 1;
                        }
                    }
                }
            }
        }
        assert_eq!(compared, 2 * 4 * 8 * 2 * 2 * 3);
    }

    #[test]
    fn a_picture_is_opaque_when_every_pixel_is_after_its_effects() {
        let size = IntSize::from_wh(9, 9).unwrap();
        let opaque = |data: &[u8], effects: &[_]| {
            let image = decoded_image(data.to_vec(), size, (9.0, 9.0), effects).unwrap();
            is_opaque(image.pixmap.data())
        };
        let mut data = vec![255; 9 * 9 * 4];
        assert!(opaque(&data, &[]));
        assert!(!opaque(
            &data,
            &[pptx_render::ImageEffect::Alpha { amount: 0.5 }]
        ));
        data[9 * 9 * 4 - 1] = 254;
        assert!(!opaque(&data, &[]));
    }

    #[test]
    fn overlapping_clipped_dashes_preserve_stroke_opacity() {
        let mut builder = PathBuilder::new();
        builder.move_to(8.0, 8.0);
        builder.line_to(104.0, 8.0);
        builder.line_to(8.0, 8.0);
        let path = builder.finish().unwrap();
        let mut target = Pixmap::new(32, 16).unwrap();
        target.fill(Color::WHITE);
        let slide_stroke = SlideStroke {
            join: None,
            color: "#ff000080".to_owned(),
            width: 4.0,
            dashed: true,
            dash_style: None,
            head_end: None,
            tail_end: None,
            paint: None,
        };
        let (paint, stroke) = stroke_paint(&slide_stroke, [0.0, 0.0, 32.0, 16.0])
            .unwrap()
            .unwrap();
        let pattern = stroke_dash_pattern(&slide_stroke).unwrap_or_default();
        stroke_visible_path(
            &mut target,
            &path,
            &paint,
            &stroke,
            &pattern,
            Transform::identity(),
            None,
        )
        .unwrap();
        let single = target.pixel(10, 8).unwrap();
        assert!((126..=128).contains(&single.green()));
        assert_eq!(target.pixel(14, 8), Some(single));
        assert_eq!(target.pixel(18, 8), Some(single));
    }

    #[test]
    fn extreme_bent_connector_guides_paint_visible_dashes_at_the_original_phase() {
        let fonts = FontStore::new();
        let images = AssetMap::new();
        let resources = RenderResources::new(&fonts, &images);
        for (guide, painted, gap) in [(1e37, 160, 154), (-1e37, 10, 17)] {
            let commands = ooxml_drawingml::connector_geometry_for_rendering(
                "bentConnector3",
                &std::collections::HashMap::from([("adj1".to_owned(), guide)]),
            )
            .unwrap();
            let mut list = empty_list(192.0, 160.0);
            list.primitives.push(Primitive::Shape {
                clip: None,
                even_odd: false,
                object_id: 1,
                shape_id: None,
                name: "Connector".to_owned(),
                x: 32.0,
                y: 24.0,
                w: 96.0,
                h: 96.0,
                geometry: "bentConnector3".to_owned(),
                geometry_fallback: false,
                adjust_values: Default::default(),
                path: commands,
                fill: None,
                stroke: Some(SlideStroke {
                    join: None,
                    color: "#ff0000".to_owned(),
                    width: 4.0,
                    dashed: true,
                    dash_style: None,
                    head_end: None,
                    tail_end: None,
                    paint: None,
                }),
                shadow: None,
                transform: SlideTransform::default(),
            });
            let png = render_png(&list, &resources).unwrap();
            let pixmap = Pixmap::decode_png(&png).unwrap();
            assert_eq!(pixmap.pixel(painted, 120).unwrap().green(), 0, "{guide}");
            assert_eq!(pixmap.pixel(gap, 120).unwrap().green(), 255, "{guide}");
        }
    }

    #[test]
    fn gradient_outlines_paint_shapes_images_and_zero_height_lines() {
        let fonts = FontStore::new();
        let images = AssetMap::new();
        for kind in ["line", "rect", "image"] {
            let mut list = empty_list(240.0, 160.0);
            let stroke = SlideStroke {
                join: None,
                color: "#00FF00".into(),
                width: 8.0,
                dashed: false,
                dash_style: None,
                head_end: None,
                tail_end: None,
                paint: Some(SlidePaint::Gradient {
                    gradient_type: GradientType::Linear,
                    angle_deg: Some(0.0),
                    stops: vec![
                        pptx_render::GradientStop {
                            position: 0.0,
                            color: "#FF0000".into(),
                        },
                        pptx_render::GradientStop {
                            position: 1.0,
                            color: "#0000FF".into(),
                        },
                    ],
                }),
            };
            let h = if kind == "line" { 0.0 } else { 80.0 };
            list.primitives.push(if kind == "image" {
                Primitive::Image {
                    destination: None,
                    tile: None,
                    geometry_fallback: false,
                    object_id: 1,
                    shape_id: None,
                    name: kind.into(),
                    x: 20.0,
                    y: 40.0,
                    w: 200.0,
                    h,
                    asset_id: None,
                    effects: Vec::new(),
                    crop: ImageCrop::default(),
                    path: None,
                    stroke: Some(stroke),
                    shadow: None,
                    transform: SlideTransform::default(),
                }
            } else {
                Primitive::Shape {
                    clip: None,
                    even_odd: false,
                    shadow: None,
                    object_id: 1,
                    shape_id: None,
                    name: kind.into(),
                    x: 20.0,
                    y: 40.0,
                    w: 200.0,
                    h,
                    geometry: kind.into(),
                    adjust_values: Default::default(),
                    path: ooxml_drawingml::preset_geometry_to_path(kind, &Default::default(), 2.5)
                        .unwrap(),
                    geometry_fallback: false,
                    fill: None,
                    stroke: Some(stroke),
                    transform: SlideTransform::default(),
                }
            });
            let resources = RenderResources::new(&fonts, &images);
            let rendered = render_slide(&list, &resources, &RenderOptions::default()).unwrap();
            assert_eq!(rendered.unavailable_images, 0, "{kind}");
            let pixmap = Pixmap::decode_png(&rendered.bytes).unwrap();
            let left = pixmap.pixel(30, 40).unwrap().demultiply();
            let right = pixmap.pixel(210, 40).unwrap().demultiply();
            assert!(left.red() > 225 && left.blue() < 30, "{kind}: {left:?}");
            assert!(right.blue() > 225 && right.red() < 30, "{kind}: {right:?}");
        }
    }

    #[test]
    fn gradient_oval_tail_samples_the_outline_at_its_position() {
        let fonts = FontStore::new();
        let images = AssetMap::new();
        let resources = RenderResources::new(&fonts, &images);
        let mut list = empty_list(240.0, 80.0);
        list.primitives.push(Primitive::Shape {
            clip: None,
            even_odd: false,
            shadow: None,
            object_id: 1,
            shape_id: None,
            name: "Connector".into(),
            x: 20.0,
            y: 40.0,
            w: 200.0,
            h: 0.0,
            geometry: "line".into(),
            adjust_values: Default::default(),
            path: vec![
                GeometryPathCommand::Move { x: 0.0, y: 0.0 },
                GeometryPathCommand::Line { x: 1.0, y: 1.0 },
            ],
            geometry_fallback: false,
            fill: None,
            stroke: Some(SlideStroke {
                join: None,
                color: "#FF0000".into(),
                width: 2.0,
                dashed: false,
                dash_style: None,
                head_end: None,
                tail_end: Some(StrokeEnd {
                    kind: "oval".into(),
                    width: 18.0,
                    length: 18.0,
                }),
                paint: Some(SlidePaint::Gradient {
                    gradient_type: GradientType::Linear,
                    angle_deg: Some(0.0),
                    stops: vec![
                        pptx_render::GradientStop {
                            position: 0.0,
                            color: "#FF0000".into(),
                        },
                        pptx_render::GradientStop {
                            position: 1.0,
                            color: "#0000FF".into(),
                        },
                    ],
                }),
            }),
            transform: SlideTransform::default(),
        });
        let pixmap = Pixmap::decode_png(&render_png(&list, &resources).unwrap()).unwrap();
        let tail = pixmap.pixel(214, 44).unwrap().demultiply();
        assert!(tail.blue() > 225 && tail.red() < 30, "{tail:?}");
    }

    fn empty_list(width: f32, height: f32) -> SurfaceDisplayList {
        SurfaceDisplayList {
            contract_version: pptx_render::CONTRACT_VERSION,
            width,
            height,
            background: None,
            primitives: Vec::new(),
            alt_text: Default::default(),
            title_shape: None,
        }
    }

    fn resources<'a>(fonts: &'a FontStore, images: &'a AssetMap<'a>) -> RenderResources<'a> {
        RenderResources::new(fonts, images)
    }

    #[test]
    fn metafile_keys_and_fontdb_track_the_font_store_generation() {
        const FONT: &[u8] =
            include_bytes!("../../../packages/fonts/assets/LiberationSans-Regular.ttf");
        let mut fonts = FontStore::new();
        let key = image_key("a.emf", &[1, 2, 3], &[]);
        let empty = metafile_key(key, Some(&fonts));
        let mut cache = ImageCache::default();
        let first = cache.fontdb_for(&fonts);
        assert!(Arc::ptr_eq(&first, &cache.fontdb_for(&fonts)));
        fonts.register(FONT.to_vec()).unwrap();
        assert_ne!(empty, metafile_key(key, Some(&fonts)));
        let second = cache.fontdb_for(&fonts);
        assert!(!Arc::ptr_eq(&first, &second));
        assert!(Arc::ptr_eq(&second, &cache.fontdb_for(&fonts)));
    }

    #[test]
    fn blip_effects_run_before_premultiplication() {
        let mut bytes = Vec::new();
        {
            let mut encoder = png::Encoder::new(&mut bytes, 2, 1);
            encoder.set_color(png::ColorType::Rgba);
            encoder.set_depth(png::BitDepth::Eight);
            encoder
                .write_header()
                .unwrap()
                .write_image_data(&[3, 167, 223, 128, 255, 255, 255, 0])
                .unwrap();
        }
        let effects = [pptx_render::ImageEffect::BiLevel { threshold: 0.25 }];
        let image = ImageCache::default()
            .decode(
                image_key("a.png", &bytes, &effects),
                &bytes,
                &effects,
                &mut ImageBudget::default(),
            )
            .unwrap()
            .pixmap;
        assert_eq!(
            image.pixel(0, 0).unwrap(),
            ColorU8::from_rgba(255, 255, 255, 128).premultiply()
        );
        assert_eq!(image.pixel(1, 0).unwrap().alpha(), 0);
        let source = ImageCache::default()
            .decode(
                image_key("a.png", &bytes, &[]),
                &bytes,
                &[],
                &mut ImageBudget::default(),
            )
            .unwrap()
            .pixmap;
        assert_eq!(
            source.pixel(0, 0).unwrap(),
            ColorU8::from_rgba(3, 167, 223, 128).premultiply()
        );
    }

    #[test]
    fn an_svg_decode_charges_the_slide_budget_and_a_refusal_charges_nothing() {
        let bytes = br##"<svg xmlns="http://www.w3.org/2000/svg" viewBox="0 0 8 8"><rect width="8" height="8" fill="#0000ff"/></svg>"##;
        let mut budget = ImageBudget::default();
        let decoded = ImageCache::default()
            .decode(image_key("icon.svg", bytes, &[]), bytes, &[], &mut budget)
            .expect("decode")
            .pixmap;
        assert_eq!((decoded.width(), decoded.height()), (32, 32));
        assert_eq!(
            decoded.pixel(0, 0).unwrap(),
            ColorU8::from_rgba(0, 0, 255, 255).premultiply()
        );
        assert_eq!(budget.pixels, 32 * 32);

        let refused =
            br##"<svg xmlns="http://www.w3.org/2000/svg" width="100000" height="100000"/>"##;
        let mut empty = ImageBudget::default();
        assert!(
            ImageCache::default()
                .decode(
                    image_key("huge.svg", refused, &[]),
                    refused,
                    &[],
                    &mut empty
                )
                .is_none()
        );
        assert_eq!((empty.pixels, empty.bytes), (0, 0));
    }

    #[test]
    fn a_cached_decode_serves_repeats_and_distinct_effects_separately() {
        let mut bytes = Vec::new();
        {
            let mut encoder = png::Encoder::new(&mut bytes, 2, 1);
            encoder.set_color(png::ColorType::Rgba);
            encoder.set_depth(png::BitDepth::Eight);
            encoder
                .write_header()
                .unwrap()
                .write_image_data(&[3, 167, 223, 128, 255, 255, 255, 0])
                .unwrap();
        }
        let mut cache = ImageCache::default();
        let mut budget = ImageBudget::default();
        let effects = [pptx_render::ImageEffect::Grayscale];
        let first = cache
            .decode(image_key("a.png", &bytes, &[]), &bytes, &[], &mut budget)
            .unwrap()
            .pixmap;
        let repeat = cache
            .decode(image_key("a.png", &bytes, &[]), &bytes, &[], &mut budget)
            .unwrap()
            .pixmap;
        assert!(Arc::ptr_eq(&first, &repeat));
        assert_eq!(cache.decoded.len(), 1);
        let gray = cache
            .decode(
                image_key("a.png", &bytes, &effects),
                &bytes,
                &effects,
                &mut budget,
            )
            .unwrap()
            .pixmap;
        assert!(!Arc::ptr_eq(&first, &gray));
        let other_asset = cache
            .decode(image_key("b.png", &bytes, &[]), &bytes, &[], &mut budget)
            .unwrap()
            .pixmap;
        assert!(!Arc::ptr_eq(&first, &other_asset));
        assert_eq!(cache.decoded.len(), 3);
        assert!(
            budget.pixels > 0,
            "each miss still charges the slide budget"
        );
    }

    #[test]
    fn the_image_cache_evicts_oldest_first_past_its_cap() {
        let mut cache = ImageCache {
            cap: 8,
            ..ImageCache::default()
        };
        let pixmap = || DecodedImage {
            pixmap: Arc::new(Pixmap::new(1, 1).unwrap()),
            intrinsic: (1.0, 1.0),
            quarter_turn: None,
            opaque: Arc::default(),
        };
        cache.remember((1, 0), pixmap());
        cache.remember((2, 0), pixmap());
        cache.remember((3, 0), pixmap());
        assert_eq!(cache.decoded.len(), 2);
        assert!(!cache.decoded.contains_key(&(1, 0)));
        assert!(cache.decoded.contains_key(&(3, 0)));

        let mut cache = ImageCache {
            cap: 0,
            ..ImageCache::default()
        };
        cache.remember((1, 0), pixmap());
        assert!(cache.decoded.is_empty(), "an oversized entry never stores");
    }

    #[test]
    fn unordered_gradient_stops_render_like_stably_ordered_stops() {
        let fonts = FontStore::new();
        let images = AssetMap::default();
        let ordered = [
            (0.0, "#FF0000"),
            (0.5, "#00FF0080"),
            (0.5, "#FFFF00"),
            (1.0, "#0000FF"),
        ]
        .map(|(position, color)| pptx_render::GradientStop {
            position,
            color: color.to_owned(),
        });
        for gradient_type in [
            GradientType::Linear,
            GradientType::Radial,
            GradientType::Rectangular,
            GradientType::Path,
        ] {
            let render = |stops| {
                let mut list = empty_list(240.0, 135.0);
                list.background = Some(SlidePaint::Gradient {
                    gradient_type,
                    angle_deg: Some(0.0),
                    stops,
                });
                let source = list.clone();
                let rendered = render_slide(
                    &list,
                    &resources(&fonts, &images),
                    &RenderOptions::default(),
                )
                .unwrap();
                assert_eq!(list, source);
                rendered.bytes
            };
            let expected = render(ordered.to_vec());
            let actual = render([3, 1, 0, 2].map(|index| ordered[index].clone()).to_vec());
            assert!(actual == expected, "{gradient_type:?}");
            let pixels = Pixmap::decode_png(&actual).unwrap();
            assert_ne!(pixels.pixel(0, 0), pixels.pixel(120, 67));
            if gradient_type == GradientType::Linear {
                let before = pixels.pixel(119, 67).unwrap();
                let after = pixels.pixel(120, 67).unwrap();
                assert!(before.green() > 250 && before.red() < 140 && before.blue() > 120);
                assert!(after.red() > 250 && after.green() > 250 && after.blue() < 5);
            }
            let signed_zero = render(
                [(0.0, "#FF0000"), (-0.0, "#0000FF"), (1.0, "#0000FF")]
                    .map(|(position, color)| pptx_render::GradientStop {
                        position,
                        color: color.to_owned(),
                    })
                    .to_vec(),
            );
            let pixels = Pixmap::decode_png(&signed_zero).unwrap();
            let blue = ColorU8::from_rgba(0, 0, 255, 255).premultiply();
            assert!(pixels.pixels().iter().all(|pixel| *pixel == blue));
        }
    }

    #[test]
    fn metafile_clips_and_even_odd_holes_follow_picture_rotation() {
        let fonts = FontStore::new();
        let images = AssetMap::default();
        let rect = |left, top, right, bottom| {
            vec![
                GeometryPathCommand::Move { x: left, y: top },
                GeometryPathCommand::Line { x: right, y: top },
                GeometryPathCommand::Line {
                    x: right,
                    y: bottom,
                },
                GeometryPathCommand::Line { x: left, y: bottom },
                GeometryPathCommand::Close,
            ]
        };
        for rotated in [false, true] {
            let mut path = rect(-1.0, -1.0, 2.0, 2.0);
            path.extend(rect(0.25, 0.25, 0.75, 0.75));
            let mut list = empty_list(80.0, 80.0);
            list.primitives.push(Primitive::Shape {
                object_id: 1,
                shape_id: None,
                name: "metafile".into(),
                x: 20.0,
                y: 20.0,
                w: 40.0,
                h: 20.0,
                geometry: "custom".into(),
                path,
                geometry_fallback: false,
                clip: Some(rect(0.0, 0.0, 1.0, 1.0)),
                even_odd: true,
                adjust_values: Default::default(),
                fill: Some(SlidePaint::Solid {
                    color: "#ff0000".into(),
                }),
                stroke: None,
                shadow: None,
                transform: SlideTransform {
                    rotation_deg: if rotated { 90.0 } else { 0.0 },
                    ..Default::default()
                },
            });
            let png = render_png(&list, &resources(&fonts, &images)).unwrap();
            let pixels = Pixmap::decode_png(&png).unwrap();
            let at = |x, y| {
                let (x, y) = if rotated { (70 - y, x - 10) } else { (x, y) };
                pixels.pixel(x, y).unwrap().demultiply()
            };
            assert_eq!(at(25, 23), ColorU8::from_rgba(255, 0, 0, 255));
            assert_eq!(at(40, 30), ColorU8::from_rgba(255, 255, 255, 255));
            assert_eq!(at(15, 23), ColorU8::from_rgba(255, 255, 255, 255));
        }
    }

    #[test]
    fn png_dimensions_follow_the_scale() {
        let fonts = FontStore::new();
        let images = AssetMap::default();
        let rendered = render_slide(
            &empty_list(100.0, 50.0),
            &resources(&fonts, &images),
            &RenderOptions {
                scale: 2.0,
                ..RenderOptions::default()
            },
        )
        .expect("render");
        assert_eq!((rendered.width, rendered.height), (200, 100));
        assert_eq!(
            rendered.bytes[..8],
            [0x89, b'P', b'N', b'G', 0x0d, 0x0a, 0x1a, 0x0a]
        );
    }

    #[test]
    fn shadows_past_the_slide_budget_are_skipped_without_losing_shapes() {
        let fonts = FontStore::new();
        let images = AssetMap::default();
        let mut list = empty_list(256.0, 256.0);
        for object_id in 0..8 {
            list.primitives.push(Primitive::Shape {
                clip: None,
                even_odd: false,
                object_id,
                shape_id: None,
                name: "card".into(),
                x: object_id as f32 * 32.0,
                y: 40.0,
                w: 16.0,
                h: 16.0,
                geometry: "rect".into(),
                path: vec![
                    GeometryPathCommand::Move { x: 0.0, y: 0.0 },
                    GeometryPathCommand::Line { x: 1.0, y: 0.0 },
                    GeometryPathCommand::Line { x: 1.0, y: 1.0 },
                    GeometryPathCommand::Line { x: 0.0, y: 1.0 },
                    GeometryPathCommand::Close,
                ],
                geometry_fallback: false,
                adjust_values: Default::default(),
                fill: Some(SlidePaint::Solid {
                    color: "#4472C4".into(),
                }),
                stroke: None,
                shadow: Some(SlideShadow {
                    paths: Vec::new(),
                    color: "#00000066".into(),
                    blur: 0.0,
                    dx: 8.0,
                    dy: 0.0,
                    scale_x: 1.0,
                    scale_y: 1.0,
                }),
                transform: SlideTransform::default(),
            });
        }
        let options = RenderOptions {
            max_shadow_pixels: 2 * 18 * 18,
            ..RenderOptions::default()
        };
        let rendered = render_slide(&list, &resources(&fonts, &images), &options)
            .expect("shadows over budget leave the shapes intact");
        let pixels = Pixmap::decode_png(&rendered.bytes).unwrap();
        for object_id in 0..8 {
            assert_eq!(
                pixels.pixel(object_id * 32 + 8, 48).unwrap().demultiply(),
                ColorU8::from_rgba(68, 114, 196, 255)
            );
            assert_eq!(
                pixels.pixel(object_id * 32 + 20, 48).unwrap().red(),
                if object_id < 2 { 153 } else { 255 }
            );
        }

        render_slide(
            &list,
            &resources(&fonts, &images),
            &RenderOptions::default(),
        )
        .expect("the default budget is generous enough for eight small shadows");
    }

    #[test]
    fn a_shadow_lays_soft_ink_outside_the_shape_it_belongs_to() {
        let fonts = FontStore::new();
        let images = AssetMap::default();
        let square = |shadow: Option<SlideShadow>| Primitive::Shape {
            clip: None,
            even_odd: false,
            object_id: 1,
            shape_id: None,
            name: "card".into(),
            x: 40.0,
            y: 40.0,
            w: 40.0,
            h: 40.0,
            geometry: "rect".into(),
            path: vec![
                GeometryPathCommand::Move { x: 0.0, y: 0.0 },
                GeometryPathCommand::Line { x: 1.0, y: 0.0 },
                GeometryPathCommand::Line { x: 1.0, y: 1.0 },
                GeometryPathCommand::Line { x: 0.0, y: 1.0 },
                GeometryPathCommand::Close,
            ],
            geometry_fallback: false,
            adjust_values: Default::default(),
            fill: Some(SlidePaint::Solid {
                color: "#4472C4".into(),
            }),
            stroke: None,
            shadow,
            transform: SlideTransform::default(),
        };
        let render = |primitive| {
            let mut list = empty_list(160.0, 160.0);
            list.primitives.push(primitive);
            let rendered = render_slide(
                &list,
                &resources(&fonts, &images),
                &RenderOptions::default(),
            )
            .expect("render");
            Pixmap::decode_png(&rendered.bytes).expect("decode")
        };
        let ink = |pixmap: &Pixmap, x: u32, y: u32| {
            255 - pixmap
                .pixel(x, y)
                .expect("inside the surface")
                .demultiply()
                .red()
        };

        let plain = render(square(None));
        let shadowed = render(square(Some(SlideShadow {
            paths: Vec::new(),
            color: "#00000066".into(),
            blur: 8.0,
            dx: 6.0,
            dy: 6.0,
            scale_x: 1.0,
            scale_y: 1.0,
        })));

        assert_eq!(ink(&plain, 84, 84), 0);
        let near = ink(&shadowed, 84, 84);
        let far = ink(&shadowed, 92, 92);
        assert!(near > 0, "the shadow should reach past the shape");
        assert!(far < near, "the shadow should fade outwards");
        assert_eq!(ink(&shadowed, 20, 20), 0);
        assert_eq!(
            shadowed.pixel(60, 60).unwrap().demultiply(),
            plain.pixel(60, 60).unwrap().demultiply(),
            "the shape itself paints over its own shadow"
        );
    }

    fn shadow_probe(
        x: f32,
        fill: Option<&str>,
        stroke: Option<SlideStroke>,
        blur: f32,
        dx: f32,
    ) -> SurfaceDisplayList {
        let mut list = empty_list(160.0, 160.0);
        list.primitives.push(Primitive::Shape {
            clip: None,
            even_odd: false,
            object_id: 1,
            shape_id: None,
            name: "shadow probe".into(),
            x,
            y: 40.0,
            w: 40.0,
            h: 40.0,
            geometry: "rect".into(),
            path: vec![
                GeometryPathCommand::Move { x: 0.0, y: 0.0 },
                GeometryPathCommand::Line { x: 1.0, y: 0.0 },
                GeometryPathCommand::Line { x: 1.0, y: 1.0 },
                GeometryPathCommand::Line { x: 0.0, y: 1.0 },
                GeometryPathCommand::Close,
            ],
            geometry_fallback: false,
            adjust_values: Default::default(),
            fill: fill.map(|color| SlidePaint::Solid {
                color: color.into(),
            }),
            stroke,
            shadow: Some(SlideShadow {
                paths: Vec::new(),
                color: "#00000066".into(),
                blur,
                dx,
                dy: 0.0,
                scale_x: 1.0,
                scale_y: 1.0,
            }),
            transform: SlideTransform::default(),
        });
        list
    }

    fn render_probe(list: &SurfaceDisplayList, scale: f32) -> Pixmap {
        let fonts = FontStore::new();
        let images = AssetMap::default();
        let rendered = render_slide(
            list,
            &resources(&fonts, &images),
            &RenderOptions {
                scale,
                ..Default::default()
            },
        )
        .unwrap();
        Pixmap::decode_png(&rendered.bytes).unwrap()
    }

    #[test]
    fn shadows_respect_source_alpha_and_export_scale() {
        let list = shadow_probe(40.0, Some("#FF000080"), None, 0.0, 40.0);
        let one = render_probe(&list, 1.0);
        let two = render_probe(&list, 2.0);
        assert_eq!(one.pixel(115, 55).unwrap().red(), 204);
        assert_eq!(two.pixel(230, 110).unwrap().red(), 204);
        let transparent =
            render_probe(&shadow_probe(40.0, Some("#FF000000"), None, 8.0, 40.0), 1.0);
        assert_eq!(transparent.pixel(100, 55).unwrap().red(), 255);

        let list = shadow_probe(40.0, Some("#FF0000"), None, 8.0, 6.0);
        let mut doubled = list.clone();
        doubled.width *= 2.0;
        doubled.height *= 2.0;
        if let Primitive::Shape {
            x,
            y,
            w,
            h,
            shadow: Some(shadow),
            ..
        } = &mut doubled.primitives[0]
        {
            *x *= 2.0;
            *y *= 2.0;
            *w *= 2.0;
            *h *= 2.0;
            shadow.blur *= 2.0;
            shadow.dx *= 2.0;
            shadow.dy *= 2.0;
        }
        assert_eq!(render_probe(&list, 2.0), render_probe(&doubled, 1.0));
    }

    #[test]
    fn layered_shape_and_picture_shadows_composite_alpha_with_one_budget_charge() {
        let mut list = shadow_probe(40.0, Some("#FF000080"), None, 0.0, 60.0);
        let Primitive::Shape {
            path,
            shadow: Some(shadow),
            ..
        } = &mut list.primitives[0]
        else {
            panic!()
        };
        shadow.paths = vec![
            pptx_render::ShadowPath {
                path: path.clone(),
                fill: true,
                stroke: None,
            };
            2
        ];
        let picture = shadowed_image("mark", shadow.clone());
        let mut source = Pixmap::new(40, 40).unwrap();
        source.fill(Color::from_rgba8(255, 0, 0, 128));
        let bytes = source.encode_png().unwrap();
        let fonts = FontStore::new();
        let images = AssetMap::from([("mark", bytes.as_slice())]);
        let resources = resources(&fonts, &images);
        let options = RenderOptions {
            max_shadow_pixels: 42 * 42,
            ..Default::default()
        };
        for primitive in [list.primitives[0].clone(), picture] {
            list.primitives = vec![primitive];
            let rendered = render_slide(&list, &resources, &options).unwrap();
            let pixels = Pixmap::decode_png(&rendered.bytes).unwrap();
            assert_eq!(pixels.pixel(120, 60).unwrap().red(), 178);
            assert_eq!(pixels.pixel(95, 60).unwrap().red(), 255);
            let tight = RenderOptions {
                max_shadow_pixels: 42 * 42 - 1,
                ..options.clone()
            };
            let rendered = render_slide(&list, &resources, &tight).unwrap();
            let unshadowed = Pixmap::decode_png(&rendered.bytes).unwrap();
            assert_eq!(unshadowed.pixel(60, 60), pixels.pixel(60, 60));
            assert_eq!(unshadowed.pixel(120, 60).unwrap().red(), 255);
        }
    }

    #[test]
    fn an_empty_first_layer_preserves_the_open_stroke_shadow() {
        let stroke = SlideStroke {
            color: "#C00000".into(),
            width: 2.0,
            dashed: false,
            dash_style: None,
            paint: None,
            head_end: None,
            tail_end: None,
            join: None,
        };
        let mut list = shadow_probe(40.0, None, Some(stroke), 0.0, 60.0);
        let Primitive::Shape {
            path,
            stroke,
            shadow: Some(shadow),
            ..
        } = &mut list.primitives[0]
        else {
            panic!()
        };
        path.pop();
        shadow.paths = vec![pptx_render::ShadowPath {
            path: path.clone(),
            fill: false,
            stroke: stroke.take(),
        }];
        let pixels = render_probe(&list, 1.0);
        assert!(pixels.pixel(120, 40).unwrap().red() < 255);
        assert_eq!(pixels.pixel(120, 60).unwrap().red(), 255);
        assert_eq!(pixels.pixel(100, 60).unwrap().red(), 255);
    }

    #[test]
    fn a_picture_shadow_traces_the_alpha_rather_than_the_frame() {
        let mut source = Pixmap::new(80, 80).unwrap();
        for y in 20..60 {
            for x in 20..60 {
                source.pixels_mut()[y * 80 + x] =
                    ColorU8::from_rgba(49, 94, 251, 255).premultiply();
            }
        }
        let bytes = source.encode_png().unwrap();
        let fonts = FontStore::new();
        let images = AssetMap::from([("mark", bytes.as_slice())]);
        let mut list = empty_list(300.0, 200.0);
        list.primitives.push(Primitive::Image {
            destination: None,
            tile: None,
            geometry_fallback: false,
            object_id: 1,
            shape_id: None,
            name: "Mark".into(),
            x: 20.0,
            y: 40.0,
            w: 80.0,
            h: 80.0,
            asset_id: Some("mark".into()),
            effects: Vec::new(),
            crop: ImageCrop::default(),
            path: None,
            stroke: None,
            shadow: Some(SlideShadow {
                paths: Vec::new(),
                color: "#000000FF".into(),
                blur: 0.0,
                dx: 120.0,
                dy: 0.0,
                scale_x: 1.0,
                scale_y: 1.0,
            }),
            transform: SlideTransform::default(),
        });
        let rendered = render_slide(
            &list,
            &resources(&fonts, &images),
            &RenderOptions::default(),
        )
        .expect("the picture and its shadow render");
        let image = Pixmap::decode_png(&rendered.bytes).unwrap();
        assert_eq!(
            image.pixel(180, 80).unwrap(),
            ColorU8::from_rgba(0, 0, 0, 255).premultiply()
        );
        assert_eq!(
            image.pixel(145, 45).unwrap(),
            ColorU8::from_rgba(255, 255, 255, 255).premultiply(),
            "the transparent corner of the source casts nothing"
        );
    }

    fn opaque_mark() -> Vec<u8> {
        let mut source = Pixmap::new(40, 40).unwrap();
        for pixel in source.pixels_mut() {
            *pixel = ColorU8::from_rgba(255, 0, 0, 255).premultiply();
        }
        source.encode_png().unwrap()
    }

    #[test]
    fn a_tiled_picture_repeats_its_cropped_source() {
        let mut source = Pixmap::new(2, 1).unwrap();
        source.pixels_mut()[0] = ColorU8::from_rgba(255, 0, 0, 255).premultiply();
        source.pixels_mut()[1] = ColorU8::from_rgba(0, 0, 255, 255).premultiply();
        let bytes = source.encode_png().unwrap();
        let fonts = FontStore::new();
        let images = AssetMap::from([("tile", bytes.as_slice())]);
        let render = |crop: ImageCrop| {
            let mut list = empty_list(8.0, 2.0);
            list.primitives.push(Primitive::Image {
                destination: None,
                tile: Some(ImageTile {
                    scale_x: 1.0,
                    scale_y: 1.0,
                }),
                geometry_fallback: false,
                object_id: 1,
                shape_id: None,
                name: "tiled".into(),
                x: 0.0,
                y: 0.0,
                w: 8.0,
                h: 2.0,
                asset_id: Some("tile".into()),
                effects: Vec::new(),
                crop,
                path: None,
                stroke: None,
                shadow: None,
                transform: SlideTransform::default(),
            });
            let picture = render_slide(
                &list,
                &resources(&fonts, &images),
                &RenderOptions::default(),
            )
            .expect("the tiled picture renders");
            let image = Pixmap::decode_png(&picture.bytes).unwrap();
            (0..8)
                .map(|x| {
                    let pixel = image.pixel(x, 1).unwrap().demultiply();
                    (pixel.red() > 128, pixel.blue() > 128)
                })
                .collect::<Vec<_>>()
        };
        let red_blue = [(true, false), (false, true)];
        assert_eq!(render(ImageCrop::default()), red_blue.repeat(4));
        let blue_only = render(ImageCrop {
            left: 0.5,
            ..ImageCrop::default()
        });
        assert_eq!(blue_only, [(false, true)].repeat(8));
    }

    fn shadowed_image(asset: &str, shadow: SlideShadow) -> Primitive {
        Primitive::Image {
            destination: None,
            tile: None,
            geometry_fallback: false,
            object_id: 1,
            shape_id: None,
            name: "shadow probe".into(),
            x: 40.0,
            y: 40.0,
            w: 40.0,
            h: 40.0,
            asset_id: Some(asset.into()),
            effects: Vec::new(),
            crop: ImageCrop::default(),
            path: None,
            stroke: None,
            shadow: Some(shadow),
            transform: SlideTransform::default(),
        }
    }

    #[test]
    fn an_opaque_picture_casts_the_shape_shadow_byte_for_byte() {
        let bytes = opaque_mark();
        let fonts = FontStore::new();
        let images = AssetMap::from([("mark", bytes.as_slice())]);
        let mut list = empty_list(160.0, 160.0);
        list.primitives.push(shadowed_image(
            "mark",
            SlideShadow {
                paths: Vec::new(),
                color: "#00000066".into(),
                blur: 8.0,
                dx: 60.0,
                dy: 0.0,
                scale_x: 1.0,
                scale_y: 1.0,
            },
        ));
        let picture = render_slide(
            &list,
            &resources(&fonts, &images),
            &RenderOptions::default(),
        )
        .expect("the opaque picture renders");
        let shape = render_probe(&shadow_probe(40.0, Some("#FF0000"), None, 8.0, 60.0), 1.0);
        assert_eq!(Pixmap::decode_png(&picture.bytes).unwrap(), shape);
    }

    #[test]
    fn a_picture_is_looked_through_only_for_a_shadow_that_is_painted() {
        let bytes = opaque_mark();
        let fonts = FontStore::new();
        let images = AssetMap::from([("mark", bytes.as_slice())]);
        let looked_through = |cast: bool, max_shadow_pixels| {
            let mut list = empty_list(160.0, 160.0);
            let mut picture = shadowed_image(
                "mark",
                SlideShadow {
                    paths: Vec::new(),
                    color: "#00000066".into(),
                    blur: 0.0,
                    dx: 60.0,
                    dy: 0.0,
                    scale_x: 1.0,
                    scale_y: 1.0,
                },
            );
            if let Primitive::Image { shadow, .. } = &mut picture
                && !cast
            {
                *shadow = None;
            }
            list.primitives.push(picture);
            let options = RenderOptions {
                max_shadow_pixels,
                ..Default::default()
            };
            let mut cache = ImageCache::default();
            render_slide_shared(
                &list,
                &resources(&fonts, &images),
                &options,
                &mut GlyphCache::default(),
                &mut cache,
            )
            .unwrap();
            let [image] = cache.decoded.values().collect::<Vec<_>>()[..] else {
                panic!("one picture is decoded");
            };
            image.opaque.get().copied()
        };
        assert_eq!(looked_through(false, MAX_SHADOW_PIXELS), None);
        assert_eq!(looked_through(true, 0), None);
        assert_eq!(looked_through(true, MAX_SHADOW_PIXELS), Some(true));
    }

    #[test]
    fn picture_shadows_charge_the_slide_shadow_budget() {
        let bytes = opaque_mark();
        let fonts = FontStore::new();
        let images = AssetMap::from([("mark", bytes.as_slice())]);
        let resources = resources(&fonts, &images);
        let mut list = empty_list(160.0, 160.0);
        list.primitives.push(shadowed_image(
            "mark",
            SlideShadow {
                paths: Vec::new(),
                color: "#00000066".into(),
                blur: 0.0,
                dx: 60.0,
                dy: 0.0,
                scale_x: 1.0,
                scale_y: 1.0,
            },
        ));
        let options = RenderOptions {
            max_shadow_pixels: 42 * 42,
            ..Default::default()
        };
        render_slide(&list, &resources, &options).expect("one picture shadow fits the budget");
        let tight = RenderOptions {
            max_shadow_pixels: 42 * 42 - 1,
            ..options.clone()
        };
        let rendered = render_slide(&list, &resources, &tight).unwrap();
        let pixels = Pixmap::decode_png(&rendered.bytes).unwrap();
        assert_eq!(
            pixels.pixel(60, 60).unwrap().demultiply(),
            ColorU8::from_rgba(255, 0, 0, 255)
        );
        assert_eq!(pixels.pixel(120, 60).unwrap().red(), 255);
        let mut many = list.clone();
        many.primitives = vec![list.primitives[0].clone(); 3];
        let rendered = render_slide(&many, &resources, &options).unwrap();
        let pixels = Pixmap::decode_png(&rendered.bytes).unwrap();
        assert_eq!(
            pixels.pixel(60, 60).unwrap().demultiply(),
            ColorU8::from_rgba(255, 0, 0, 255)
        );
        assert_eq!(pixels.pixel(120, 60).unwrap().red(), 153);
    }

    #[test]
    fn outline_shadows_keep_the_center_hollow() {
        let stroke = SlideStroke {
            join: None,
            paint: None,
            color: "#C00000".into(),
            width: 2.0,
            dashed: false,
            dash_style: None,
            head_end: None,
            tail_end: None,
        };
        let image = render_probe(&shadow_probe(40.0, None, Some(stroke), 0.0, 8.0), 1.0);
        assert_eq!(image.pixel(60, 60).unwrap().red(), 255);
        assert_eq!(image.pixel(87, 60).unwrap().red(), 153);
    }

    #[test]
    fn scaled_shadows_apply_both_axes_and_keep_enlarged_outline_edges() {
        let mut list = shadow_probe(40.0, Some("#FF0000"), None, 0.0, 40.0);
        if let Primitive::Shape {
            shadow: Some(shadow),
            ..
        } = &mut list.primitives[0]
        {
            shadow.scale_x = 2.0;
            shadow.scale_y = 0.5;
            shadow.dy = 60.0;
        }
        for scale in [1.0, 2.0] {
            let image = render_probe(&list, scale);
            assert_eq!(
                image
                    .pixel((135.0 * scale) as u32, (90.0 * scale) as u32)
                    .unwrap()
                    .red(),
                153
            );
            assert_eq!(
                image
                    .pixel((110.0 * scale) as u32, (90.0 * scale) as u32)
                    .unwrap()
                    .red(),
                255
            );
        }
        let mut list = shadow_probe(
            40.0,
            None,
            Some(SlideStroke {
                join: None,
                color: "#FF0000".into(),
                width: 8.0,
                paint: None,
                dashed: false,
                dash_style: None,
                head_end: None,
                tail_end: None,
            }),
            0.0,
            -170.0,
        );
        if let Primitive::Shape {
            w,
            h,
            shadow: Some(shadow),
            ..
        } = &mut list.primitives[0]
        {
            *w = 4.0;
            *h = 4.0;
            shadow.scale_x = 6.0;
            shadow.scale_y = 6.0;
            shadow.dy = -170.0;
        }
        for scale in [1.0, 2.0] {
            let image = render_probe(&list, scale);
            assert_eq!(
                image
                    .pixel((50.0 * scale) as u32, (90.0 * scale) as u32)
                    .unwrap()
                    .red(),
                153
            );
        }
    }

    #[test]
    fn the_shadow_budget_is_exact_and_resets_for_each_cached_slide() {
        let fonts = FontStore::new();
        let images = AssetMap::default();
        let resources = resources(&fonts, &images);
        let mut glyphs = GlyphCache::default();
        let list = shadow_probe(40.0, Some("#FF0000"), None, 0.0, 60.0);
        let options = RenderOptions {
            max_shadow_pixels: 42 * 42,
            ..Default::default()
        };
        for _ in 0..2 {
            let rendered = render_slide_cached(&list, &resources, &options, &mut glyphs).unwrap();
            let pixels = Pixmap::decode_png(&rendered.bytes).unwrap();
            assert_eq!(pixels.pixel(120, 60).unwrap().red(), 153);
        }
        let options = RenderOptions {
            max_shadow_pixels: 42 * 42 - 1,
            ..options
        };
        let rendered = render_slide_cached(&list, &resources, &options, &mut glyphs).unwrap();
        let pixels = Pixmap::decode_png(&rendered.bytes).unwrap();
        assert_eq!(pixels.pixel(120, 60).unwrap().red(), 255);
        let mut many = list.clone();
        many.primitives = vec![list.primitives[0].clone(); 3];
        let rendered = render_slide(&many, &resources, &options).unwrap();
        let pixels = Pixmap::decode_png(&rendered.bytes).unwrap();
        assert_eq!(
            pixels.pixel(60, 60).unwrap().demultiply(),
            ColorU8::from_rgba(255, 0, 0, 255)
        );
        assert_eq!(pixels.pixel(120, 60).unwrap().red(), 255);
    }

    #[test]
    fn off_surface_shapes_still_cast_blurred_shadows_onto_the_slide() {
        let edge = render_probe(&shadow_probe(-40.0, Some("#FF0000"), None, 8.0, 0.0), 1.0);
        let inside = render_probe(&shadow_probe(40.0, Some("#FF0000"), None, 8.0, 0.0), 1.0);
        assert!(edge.pixel(2, 60).unwrap().red() < 255);
        for dx in 0..12 {
            assert_eq!(edge.pixel(dx, 60), inside.pixel(80 + dx, 60));
        }
    }

    #[test]
    fn a_slide_past_the_surface_cap_is_refused_before_allocating() {
        let fonts = FontStore::new();
        let images = AssetMap::default();
        let error = render_slide(
            &empty_list(20_000.0, 10.0),
            &resources(&fonts, &images),
            &RenderOptions::default(),
        )
        .expect_err("refuse");
        assert!(error.contains("past the"), "{error}");
    }

    #[test]
    fn an_outset_picture_keeps_its_mask_outline_and_transform_in_the_frame() {
        let fonts = FontStore::new();
        let mut source = Pixmap::new(10, 10).unwrap();
        source.fill(Color::from_rgba8(0, 0, 255, 255));
        let bytes = source.encode_png().unwrap();
        let images = AssetMap::from([("photo", bytes.as_slice())]);
        for (rotation_deg, flip_v, empty, filled) in [
            (0.0, false, (70, 40), (70, 100)),
            (0.0, true, (70, 100), (70, 40)),
            (90.0, false, (100, 70), (40, 70)),
        ] {
            let mut list = empty_list(140.0, 140.0);
            list.primitives.push(Primitive::Image {
                object_id: 1,
                shape_id: None,
                name: "Photo".into(),
                x: 20.0,
                y: 20.0,
                w: 100.0,
                h: 100.0,
                asset_id: Some("photo".into()),
                effects: Vec::new(),
                crop: ImageCrop {
                    bottom: 0.4,
                    ..Default::default()
                },
                destination: Some(ImageDestination {
                    x: 20.0,
                    y: 60.0,
                    w: 100.0,
                    h: 60.0,
                }),
                tile: None,
                path: ooxml_drawingml::preset_geometry_to_path("ellipse", &Default::default(), 1.0),
                geometry_fallback: false,
                stroke: Some(SlideStroke {
                    join: None,
                    color: "#ff00ff".into(),
                    width: 2.0,
                    dashed: false,
                    dash_style: None,
                    paint: None,
                    head_end: None,
                    tail_end: None,
                }),
                shadow: None,
                transform: SlideTransform {
                    rotation_deg,
                    flip_v,
                    ..Default::default()
                },
            });
            let rendered = render_slide(
                &list,
                &resources(&fonts, &images),
                &RenderOptions {
                    background: Background::Transparent,
                    ..Default::default()
                },
            )
            .unwrap();
            let pixels = Pixmap::decode_png(&rendered.bytes).unwrap();
            assert_eq!(pixels.pixel(empty.0, empty.1).unwrap().alpha(), 0);
            let fill = pixels.pixel(filled.0, filled.1).unwrap();
            assert_eq!(
                (fill.red(), fill.green(), fill.blue(), fill.alpha()),
                (0, 0, 255, 255)
            );
            assert_eq!(pixels.pixel(25, 110).unwrap().alpha(), 0);
            let border = pixels.pixel(70, 20).unwrap();
            assert!(border.red() > 100 && border.green() == 0 && border.blue() > 100);
        }
    }

    #[test]
    fn a_cropped_masked_picture_preserves_pixels_outline_and_parent_clip() {
        let fonts = FontStore::new();
        let mut source = Pixmap::new(100, 100).unwrap();
        for (i, pixel) in source.pixels_mut().iter_mut().enumerate() {
            *pixel =
                ColorU8::from_rgba((i % 100 * 2) as u8, (i / 100 * 2) as u8, 40, 255).premultiply();
        }
        let bytes = source.encode_png().unwrap();
        let images = AssetMap::from([("photo", bytes.as_slice())]);
        for flip_h in [false, true] {
            for parent_clip in [false, true] {
                let image = Primitive::Image {
                    destination: None,
                    tile: None,
                    geometry_fallback: false,
                    object_id: 1,
                    shape_id: None,
                    name: "Photo".into(),
                    x: 100.0,
                    y: 50.0,
                    w: 200.0,
                    h: 100.0,
                    asset_id: Some("photo".into()),
                    effects: Vec::new(),
                    crop: ImageCrop {
                        left: 0.1,
                        top: 0.2,
                        right: 0.3,
                        bottom: 0.1,
                    },
                    path: ooxml_drawingml::preset_geometry_to_path(
                        "ellipse",
                        &Default::default(),
                        2.0,
                    ),
                    stroke: Some(SlideStroke {
                        join: None,
                        color: "#ff00ff".into(),
                        width: 2.0,
                        dashed: false,
                        dash_style: None,
                        paint: None,
                        head_end: None,
                        tail_end: None,
                    }),
                    shadow: None,
                    transform: SlideTransform {
                        flip_h,
                        ..Default::default()
                    },
                };
                let mut list = empty_list(400.0, 200.0);
                list.primitives.push(if parent_clip {
                    Primitive::Chart {
                        object_id: 2,
                        shape_id: None,
                        name: "Parent".into(),
                        x: 175.0,
                        y: 0.0,
                        w: 225.0,
                        h: 200.0,
                        label: String::new(),
                        primitives: vec![image],
                        transform: SlideTransform::default(),
                        data: None,
                    }
                } else {
                    image
                });
                let rendered = render_slide(
                    &list,
                    &resources(&fonts, &images),
                    &RenderOptions {
                        background: Background::Transparent,
                        ..Default::default()
                    },
                )
                .unwrap();
                assert_eq!(rendered.skipped_images, 0);
                let pixels = Pixmap::decode_png(&rendered.bytes).unwrap();
                let kept = pixels.pixel(250, 125).unwrap();
                let expected_red = if flip_h { 50 } else { 110 };
                assert!(kept.red().abs_diff(expected_red) <= 2, "{kept:?}");
                assert!(kept.green().abs_diff(145) <= 2, "{kept:?}");
                assert_eq!(kept.blue(), 40);
                assert_eq!(kept.alpha(), 255);
                assert_eq!(
                    pixels.pixel(150, 100).unwrap().alpha(),
                    if parent_clip { 0 } else { 255 }
                );
                assert_eq!(pixels.pixel(299, 51).unwrap().alpha(), 0);
                assert_eq!(pixels.pixel(250, 45).unwrap().alpha(), 0);
                let border = pixels.pixel(287, 75).unwrap();
                assert!(
                    border.red() > 100 && border.green() < 10 && border.blue() > 100,
                    "{border:?}"
                );
            }
        }
    }

    fn split_source_svg() -> Vec<u8> {
        concat!(
            r##"<svg xmlns="http://www.w3.org/2000/svg" viewBox="0 0 4 4">"##,
            r##"<rect x="0" y="0" width="2" height="4" fill="#ff0000"/>"##,
            r##"<rect x="2" y="0" width="2" height="4" fill="#0000ff"/></svg>"##
        )
        .as_bytes()
        .to_vec()
    }

    fn split_source_png() -> Vec<u8> {
        let mut source = Pixmap::new(4, 4).unwrap();
        for (index, pixel) in source.pixels_mut().iter_mut().enumerate() {
            let blue = index % 4 >= 2;
            *pixel = if blue {
                ColorU8::from_rgba(0, 0, 255, 255)
            } else {
                ColorU8::from_rgba(255, 0, 0, 255)
            }
            .premultiply();
        }
        source.encode_png().unwrap()
    }

    fn picture_on_a_strip(asset: &str, crop: ImageCrop) -> SurfaceDisplayList {
        let mut list = empty_list(400.0, 100.0);
        list.primitives.push(Primitive::Image {
            destination: None,
            tile: None,
            geometry_fallback: false,
            object_id: 1,
            shape_id: None,
            name: "picture".into(),
            x: 100.0,
            y: 20.0,
            w: 200.0,
            h: 60.0,
            asset_id: Some(asset.to_owned()),
            effects: Vec::new(),
            crop,
            path: None,
            stroke: None,
            shadow: None,
            transform: SlideTransform::default(),
        });
        list
    }

    #[test]
    fn a_png_that_ends_without_its_closing_chunk_paints() {
        let fonts = FontStore::new();
        let png = split_source_png();
        assert_eq!(&png[png.len() - 8..png.len() - 4], b"IEND");
        let cut = &png[..png.len() - 12];
        let images = AssetMap::from([("whole.png", png.as_slice()), ("cut.png", cut)]);
        let render = |asset: &str| {
            render_slide(
                &picture_on_a_strip(asset, ImageCrop::default()),
                &resources(&fonts, &images),
                &RenderOptions::default(),
            )
            .expect("render")
        };
        let whole = render("whole.png");
        let cut = render("cut.png");
        assert_eq!(cut.skipped_images, 0);
        assert_eq!(cut.bytes, whole.bytes);
    }

    #[test]
    fn an_svg_picture_paints_and_crops_like_the_raster_picture_it_matches() {
        let fonts = FontStore::new();
        let svg = split_source_svg();
        let png = split_source_png();
        let images = AssetMap::from([("icon.svg", svg.as_slice()), ("icon.png", png.as_slice())]);
        let render = |asset: &str, crop: ImageCrop| {
            let slide = render_slide(
                &picture_on_a_strip(asset, crop),
                &resources(&fonts, &images),
                &RenderOptions {
                    background: Background::Transparent,
                    ..RenderOptions::default()
                },
            )
            .expect("render");
            assert_eq!(slide.skipped_images, 0, "{asset}");
            Pixmap::decode_png(&slide.bytes).unwrap()
        };

        let whole_svg = render("icon.svg", ImageCrop::default());
        let whole_png = render("icon.png", ImageCrop::default());
        assert_eq!(
            whole_svg.pixel(120, 50).unwrap(),
            ColorU8::from_rgba(255, 0, 0, 255).premultiply()
        );
        assert_eq!(
            whole_svg.pixel(280, 50).unwrap(),
            ColorU8::from_rgba(0, 0, 255, 255).premultiply()
        );
        for (x, y) in [(120, 50), (280, 50)] {
            assert_eq!(
                whole_svg.pixel(x, y).unwrap(),
                whole_png.pixel(x, y).unwrap(),
                "stretched to the frame at {x},{y}"
            );
        }
        for (x, y) in [(50, 50), (350, 50), (200, 5), (200, 95)] {
            assert_eq!(
                whole_svg.pixel(x, y).unwrap().alpha(),
                0,
                "outside the frame at {x},{y}"
            );
        }

        let crop = ImageCrop {
            left: 0.5,
            ..ImageCrop::default()
        };
        let cropped_svg = render("icon.svg", crop);
        let cropped_png = render("icon.png", crop);
        assert_eq!(
            cropped_svg.pixel(250, 50).unwrap(),
            ColorU8::from_rgba(0, 0, 255, 255).premultiply()
        );
        assert_eq!(
            cropped_svg.pixel(250, 50).unwrap(),
            cropped_png.pixel(250, 50).unwrap()
        );
        for pixels in [&cropped_svg, &cropped_png] {
            for x in [110, 150, 200, 290] {
                let pixel = pixels.pixel(x, 50).unwrap();
                assert!(
                    pixel.blue() > pixel.red(),
                    "the discarded half leaks in at {x}: {pixel:?}"
                );
            }
        }
    }

    #[test]
    fn refused_and_oversized_metafiles_are_skipped() {
        let source = include_bytes!("../../pptx-render/tests/fixtures/metafile-text.emf");
        let mut oversized = source.to_vec();
        oversized.resize(16 * 1024 * 1024 + 1, 0);
        let fonts = FontStore::new();
        for bytes in [&source[..44], oversized.as_slice()] {
            let images = AssetMap::from([("refused.emf", bytes)]);
            let rendered = render_slide(
                &picture_on_a_strip("refused.emf", ImageCrop::default()),
                &resources(&fonts, &images),
                &RenderOptions::default(),
            )
            .unwrap();
            assert_eq!(rendered.skipped_images, 1);
        }
    }

    #[test]
    fn an_svg_the_sandbox_refuses_is_skipped_and_counted() {
        let fonts = FontStore::new();
        let deep = format!(
            r##"<svg xmlns="http://www.w3.org/2000/svg" viewBox="0 0 4 4">{}{}</svg>"##,
            "<g>".repeat(MAX_SVG_DEPTH + 1),
            "</g>".repeat(MAX_SVG_DEPTH + 1)
        );
        let fills = r##"<rect width="96" height="96" fill="#f00"/>"##.repeat(10_000);
        let refused: Vec<Vec<u8>> = vec![
            br##"<!DOCTYPE svg [<!ENTITY a SYSTEM "file:///etc/passwd">]><svg xmlns="http://www.w3.org/2000/svg" viewBox="0 0 4 4"><desc>&a;</desc></svg>"##.to_vec(),
            br##"<svg xmlns="http://www.w3.org/2000/svg" viewBox="0 0 4 4"><use href="https://example.invalid/p.svg#icon"/></svg>"##.to_vec(),
            deep.into_bytes(),
            br##"<svg xmlns="http://www.w3.org/2000/svg" width="100000" height="100000"><rect width="100000" height="100000" fill="#000"/></svg>"##.to_vec(),
            format!(
                r##"<svg xmlns="http://www.w3.org/2000/svg" viewBox="0 0 4 4"><desc>{}</desc></svg>"##,
                " ".repeat(MAX_SVG_BYTES)
            )
            .into_bytes(),
            svg::fixtures::marker_chain(6, 12).into_bytes(),
            br##"<svg xmlns="http://www.w3.org/2000/svg" viewBox="0 0 10 10"><marker id="m" markerWidth="1e30" markerHeight="1e30" viewBox="0 0 1 1"><rect width="1" height="1"/></marker><path d="M0 0L5 5" stroke="#000" stroke-width="1e30" marker-end="url(#m)"/></svg>"##.to_vec(),
            svg::fixtures::use_fan_out(10, 10).into_bytes(),
            svg::fixtures::use_chain(256).into_bytes(),
            svg::fixtures::document(r##"<g id="a"><use href="#b"/></g><g id="b"><use href="#a"/></g>"##).into_bytes(),
            svg::fixtures::document(&fills).into_bytes(),
            svg::fixtures::opacity_nest(MAX_SVG_LAYER_DEPTH + 1).into_bytes(),
            svg::fixtures::document(r##"<rect width="96" height="96" fill="URL(http://example.invalid/p.svg#g)"/>"##).into_bytes(),
        ];
        for (index, bytes) in refused.iter().enumerate() {
            let images = AssetMap::from([("icon.svg", bytes.as_slice())]);
            let rendered = render_slide(
                &picture_on_a_strip("icon.svg", ImageCrop::default()),
                &resources(&fonts, &images),
                &RenderOptions::default(),
            )
            .expect("render");
            assert_eq!(rendered.skipped_images, 1, "refused document {index}");
        }
    }

    fn render_strip(asset: &[u8]) -> (usize, Pixmap) {
        let fonts = FontStore::new();
        let images = AssetMap::from([("icon.svg", asset)]);
        let rendered = render_slide(
            &picture_on_a_strip("icon.svg", ImageCrop::default()),
            &resources(&fonts, &images),
            &RenderOptions {
                background: Background::Transparent,
                ..RenderOptions::default()
            },
        )
        .expect("render");
        (
            rendered.skipped_images,
            Pixmap::decode_png(&rendered.bytes).unwrap(),
        )
    }

    #[test]
    fn a_hyperlink_and_an_embedded_raster_leave_the_shapes_drawn() {
        let source = concat!(
            r##"<svg xmlns="http://www.w3.org/2000/svg" xmlns:xlink="http://www.w3.org/1999/xlink" viewBox="0 0 4 4">"##,
            r##"<a xlink:href="https://example.invalid/"><rect width="2" height="4" fill="#ff0000"/></a>"##,
            r##"<image x="2" width="2" height="4" preserveAspectRatio="none" "##,
            r##"href="data:image/png;base64,iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAYAAAAfFcSJAAAADUlEQVR4nGNgYPj/HwADAgH/5ncLrgAAAABJRU5ErkJggg=="/></svg>"##
        );
        let (skipped, strip) = render_strip(source.as_bytes());
        assert_eq!(skipped, 0);
        assert_eq!(
            strip.pixel(150, 50).unwrap(),
            ColorU8::from_rgba(255, 0, 0, 255).premultiply(),
            "the linked rect draws"
        );
        assert_eq!(
            strip.pixel(250, 50).unwrap().alpha(),
            0,
            "the embedded raster is dropped"
        );
    }

    #[test]
    fn an_office_icon_with_a_stylesheet_and_a_gradient_renders() {
        let source = concat!(
            r##"<svg viewBox="0 0 96 96" xmlns="http://www.w3.org/2000/svg" xmlns:xlink="http://www.w3.org/1999/xlink" id="Icons_Gear" overflow="hidden">"##,
            "<style>\n.MsftOfcThm_Accent1_Fill_v2 {\n fill:#4472C4; \n}\n</style>",
            r##"<defs><linearGradient x1="48" y1="0" x2="96" y2="0" gradientUnits="userSpaceOnUse" id="fill">"##,
            r##"<stop offset="0" stop-color="#FF0000"/><stop offset="1" stop-color="#0000FF"/></linearGradient></defs>"##,
            r##"<g id="Icons"><path d="M0 0H48V96H0Z" class="MsftOfcThm_Accent1_Fill_v2"/>"##,
            r##"<path d="M48 0H96V96H48Z" fill="url(#fill)"/></g></svg>"##
        );
        let (skipped, strip) = render_strip(source.as_bytes());
        assert_eq!(skipped, 0);
        assert_eq!(
            strip.pixel(150, 50).unwrap(),
            ColorU8::from_rgba(0x44, 0x72, 0xc4, 255).premultiply(),
            "the class rule fills the left half"
        );
        let blend = strip.pixel(250, 50).unwrap();
        assert!(
            blend.red() > 64 && blend.blue() > 64 && blend.green() < 16,
            "the gradient spans the right half: {blend:?}"
        );
    }

    #[test]
    fn an_svg_layer_is_charged_before_it_allocates() {
        let bytes = br##"<svg xmlns="http://www.w3.org/2000/svg" viewBox="0 0 8 8"><g opacity="0.5"><rect width="8" height="8" fill="#0000ff"/></g></svg>"##;
        let mut budget = ImageBudget::default();
        ImageCache::default()
            .decode(image_key("icon.svg", bytes, &[]), bytes, &[], &mut budget)
            .expect("decode");
        assert!(
            (32 * 32 + 36 * 36..=32 * 32 + 38 * 38).contains(&budget.pixels),
            "the output raster plus the layer its opacity group paints into: {}",
            budget.pixels
        );
    }

    #[test]
    fn a_tiled_svg_repeats_with_the_period_of_the_raster_it_matches() {
        let svg = concat!(
            r##"<svg xmlns="http://www.w3.org/2000/svg" viewBox="0 0 10 10">"##,
            r##"<rect width="5" height="10" fill="#ff0000"/><rect x="5" width="5" height="10" fill="#0000ff"/></svg>"##
        );
        let mut halves = Pixmap::new(10, 10).unwrap();
        for (index, pixel) in halves.pixels_mut().iter_mut().enumerate() {
            *pixel = if index % 10 < 5 {
                ColorU8::from_rgba(255, 0, 0, 255)
            } else {
                ColorU8::from_rgba(0, 0, 255, 255)
            }
            .premultiply();
        }
        let png = halves.encode_png().unwrap();
        let fonts = FontStore::new();
        let images = AssetMap::from([("tile.svg", svg.as_bytes()), ("tile.png", png.as_slice())]);
        let render = |asset: &str| {
            let mut list = empty_list(200.0, 100.0);
            list.primitives.push(Primitive::Image {
                destination: None,
                tile: Some(ImageTile {
                    scale_x: 1.0,
                    scale_y: 1.0,
                }),
                geometry_fallback: false,
                object_id: 1,
                shape_id: None,
                name: "tiled".into(),
                x: 0.0,
                y: 0.0,
                w: 200.0,
                h: 100.0,
                asset_id: Some(asset.into()),
                effects: Vec::new(),
                crop: ImageCrop::default(),
                path: None,
                stroke: None,
                shadow: None,
                transform: SlideTransform::default(),
            });
            let rendered = render_slide(
                &list,
                &resources(&fonts, &images),
                &RenderOptions::default(),
            )
            .expect("render");
            assert_eq!(rendered.skipped_images, 0, "{asset}");
            let image = Pixmap::decode_png(&rendered.bytes).unwrap();
            (0..20)
                .flat_map(|period| [period * 10 + 2, period * 10 + 7])
                .map(|x| {
                    let pixel = image.pixel(x, 50).unwrap();
                    pixel.red() > pixel.blue()
                })
                .collect::<Vec<_>>()
        };
        let raster = render("tile.png");
        assert_eq!(raster, [true, false].repeat(20), "red then blue every 10px");
        assert_eq!(render("tile.svg"), raster);
    }

    #[test]
    fn a_missing_asset_is_skipped_and_counted() {
        let fonts = FontStore::new();
        let images = AssetMap::default();
        for (asset_id, unavailable) in [(None, 0), (Some("ppt/media/image1.png"), 1)] {
            let mut list = empty_list(100.0, 100.0);
            list.primitives.push(Primitive::Image {
                destination: None,
                tile: None,
                geometry_fallback: false,
                object_id: 1,
                shape_id: None,
                name: "picture".into(),
                x: 0.0,
                y: 0.0,
                w: 50.0,
                h: 50.0,
                asset_id: asset_id.map(str::to_owned),
                effects: Vec::new(),
                crop: ImageCrop::default(),
                path: None,
                stroke: None,
                shadow: None,
                transform: SlideTransform::default(),
            });
            let rendered = render_slide(
                &list,
                &resources(&fonts, &images),
                &RenderOptions::default(),
            )
            .expect("render");
            assert_eq!(rendered.skipped_images, 1, "asset_id: {asset_id:?}");
            assert_eq!(
                rendered.unavailable_images, unavailable,
                "asset_id: {asset_id:?}"
            );
        }
    }

    #[test]
    fn a_transparent_background_leaves_uncovered_pixels_clear() {
        let fonts = FontStore::new();
        let images = AssetMap::default();
        let rendered = render_slide(
            &empty_list(4.0, 4.0),
            &resources(&fonts, &images),
            &RenderOptions {
                background: Background::Transparent,
                ..RenderOptions::default()
            },
        )
        .expect("render");
        let decoded = Pixmap::decode_png(&rendered.bytes).expect("decode");
        assert!(decoded.pixels().iter().all(|pixel| pixel.alpha() == 0));
    }

    /// A clipped primitive off the surface must cost no mask at all, and must
    /// not smuggle pixels onto a surface it does not overlap.
    #[test]
    fn a_clipped_primitive_off_the_surface_draws_nothing() {
        let fonts = FontStore::new();
        let images = AssetMap::default();
        let mut list = empty_list(64.0, 64.0);
        list.primitives.push(Primitive::Chart {
            object_id: 1,
            shape_id: None,
            name: "chart".into(),
            x: 500.0,
            y: 500.0,
            w: 100.0,
            h: 100.0,
            label: "offscreen".into(),
            primitives: vec![Primitive::Shape {
                clip: None,
                even_odd: false,
                object_id: 2,
                shape_id: None,
                name: "bar".into(),
                x: 0.0,
                y: 0.0,
                w: 64.0,
                h: 64.0,
                geometry: "rect".into(),
                path: vec![
                    GeometryPathCommand::Move { x: 0.0, y: 0.0 },
                    GeometryPathCommand::Line { x: 1.0, y: 0.0 },
                    GeometryPathCommand::Line { x: 1.0, y: 1.0 },
                    GeometryPathCommand::Close,
                ],
                geometry_fallback: false,
                adjust_values: Default::default(),
                fill: Some(SlidePaint::Solid {
                    color: "#ff0000".into(),
                }),
                stroke: None,
                shadow: None,
                transform: SlideTransform::default(),
            }],
            transform: SlideTransform::default(),
            data: None,
        });
        let rendered = render_slide(
            &list,
            &resources(&fonts, &images),
            &RenderOptions::default(),
        )
        .expect("render");
        let decoded = Pixmap::decode_png(&rendered.bytes).expect("decode");
        assert!(
            decoded
                .pixels()
                .iter()
                .all(|pixel| pixel.demultiply() == ColorU8::from_rgba(255, 255, 255, 255)),
            "an off-surface chart painted onto the slide"
        );
    }

    #[test]
    fn geometry_commands_scale_by_the_primitive_box() {
        let path = geometry_path(
            &[
                GeometryPathCommand::Move { x: 0.0, y: 0.0 },
                GeometryPathCommand::Line { x: 1.0, y: 1.0 },
                GeometryPathCommand::Close,
            ],
            10.0,
            20.0,
            100.0,
            50.0,
        )
        .expect("path");
        let bounds = path.bounds();
        assert_eq!((bounds.left(), bounds.top()), (10.0, 20.0));
        assert_eq!((bounds.right(), bounds.bottom()), (110.0, 70.0));
    }

    #[test]
    fn colors_parse_the_forms_the_layout_pass_emits() {
        assert_eq!(
            parse_color("#ff0000").expect("red"),
            Color::from_rgba8(255, 0, 0, 255)
        );
        assert_eq!(
            parse_color("#f00").expect("red"),
            Color::from_rgba8(255, 0, 0, 255)
        );
        assert_eq!(
            parse_color("transparent").expect("clear"),
            Color::TRANSPARENT
        );
        assert!(parse_color("rebeccapurple").is_err());
    }

    fn gif_bytes(width: u32, height: u32) -> Vec<u8> {
        let mut gif = Vec::new();
        {
            let mut encoder = image::codecs::gif::GifEncoder::new(&mut gif);
            let pixels = vec![0u8; (width * height * 3) as usize];
            encoder
                .encode(&pixels, width, height, image::ExtendedColorType::Rgb8)
                .expect("encode gif");
        }
        gif
    }

    #[test]
    fn a_full_slide_shows_a_photo_smaller_and_leaves_the_next_slide_the_whole_one() {
        let mut png = Vec::new();
        let mut encoder = png::Encoder::new(&mut png, 3000, 2000);
        encoder.set_color(png::ColorType::Grayscale);
        encoder
            .write_header()
            .unwrap()
            .write_image_data(&vec![90; 3000 * 2000])
            .unwrap();
        let mut cache = ImageCache::default();
        let mut decode = |budget: &mut ImageBudget| {
            let image = cache.decode(image_key("a.png", &png, &[]), &png, &[], budget)?;
            assert_eq!(image.intrinsic, (3000.0, 2000.0));
            Some((image.pixmap.width(), image.pixmap.height()))
        };
        let full = || ImageBudget {
            pixels: MAX_SLIDE_IMAGE_PIXELS - 5_999_999,
            ..ImageBudget::default()
        };
        let mut slide = full();
        for _ in 0..2 {
            assert_eq!(decode(&mut slide), Some((2443, 1629)));
            assert_eq!(slide.reduced, 6_000_000);
            assert_eq!(slide.bytes, 2443 * 1629 * 4);
        }
        assert_eq!(decode(&mut ImageBudget::default()), Some((3000, 2000)));
        let mut huge = Vec::new();
        let mut encoder = png::Encoder::new(&mut huge, 6000, 6000);
        encoder.set_color(png::ColorType::Grayscale);
        encoder
            .write_header()
            .unwrap()
            .write_image_data(&vec![90; 6000 * 6000])
            .unwrap();
        for (left, side) in [(4096 * 4096 * 4, 4096), (4096 * 4096 * 4 - 1, 1997)] {
            let mut slide = ImageBudget {
                bytes: MAX_SLIDE_IMAGE_BYTES - left,
                ..ImageBudget::default()
            };
            let image = ImageCache::default()
                .decode(image_key("c.png", &huge, &[]), &huge, &[], &mut slide)
                .expect("photo");
            assert_eq!(image.pixmap.width(), side);
            assert_eq!(image.intrinsic, (6000.0, 6000.0));
        }
        let mut unread = ImageBudget {
            reduced: ooxml_raster::downscale::MAX_PAGE_REDUCED_PIXELS,
            ..full()
        };
        let other = [png.as_slice(), b" "].concat();
        let key = image_key("b.png", &other, &[]);
        assert!(
            ImageCache::default()
                .decode(key, &other, &[], &mut unread)
                .is_none()
        );
    }

    #[test]
    fn a_gif_frame_past_its_screen_is_refused_once_the_budget_is_spent() {
        let mut gif = gif_bytes(64, 64);
        gif[6] = 1;
        gif[7] = 0;
        gif[8] = 1;
        gif[9] = 0;
        let mut budget = ImageBudget {
            pixels: MAX_SLIDE_IMAGE_PIXELS - 16,
            bytes: MAX_SLIDE_IMAGE_BYTES - 1024,
            ..ImageBudget::default()
        };
        assert!(budget.decode_raster(&gif).is_none());

        let gif = gif_bytes(64, 64);
        let mut budget = ImageBudget::default();
        let (_, size) = budget.decode_raster(&gif).expect("ordinary gif decodes");
        assert_eq!((size.width(), size.height()), (64, 64));
    }

    /// An uncompressed 8-bit CMYK TIFF with an alpha sample per pixel.
    fn cmyka_tiff(width: u16, height: u16, samples: &[u8]) -> Vec<u8> {
        cmyka_tiff_tagged(width, height, samples, 1, 5, &[])
    }

    fn cmyka_tiff_tagged(
        width: u16,
        height: u16,
        samples: &[u8],
        compression: u32,
        per_pixel: u16,
        extra: &[(u16, u16, u32, u32)],
    ) -> Vec<u8> {
        let count = 10 + extra.len();
        let bits_offset = 8 + 2 + count * 12 + 4;
        let extras = per_pixel - 4;
        let extras_offset = bits_offset + usize::from(per_pixel) * 2;
        let data_offset = extras_offset + usize::from(extras) * 2;
        let mut entries: Vec<(u16, u16, u32, u32)> = vec![
            (256, 3, 1, u32::from(width)),
            (257, 3, 1, u32::from(height)),
            (258, 3, u32::from(per_pixel), bits_offset as u32),
            (259, 3, 1, compression),
            (262, 3, 1, 5),
            (273, 4, 1, data_offset as u32),
            (277, 3, 1, u32::from(per_pixel)),
            (278, 3, 1, u32::from(height)),
            (279, 4, 1, samples.len() as u32),
            (
                338,
                3,
                u32::from(extras),
                if extras == 1 { 2 } else { extras_offset as u32 },
            ),
        ];
        entries.extend_from_slice(extra);
        entries.sort_by_key(|entry| entry.0);
        let mut tiff = b"II*\0\x08\0\0\0".to_vec();
        tiff.extend_from_slice(&(entries.len() as u16).to_le_bytes());
        for (tag, kind, count, value) in entries {
            tiff.extend_from_slice(&tag.to_le_bytes());
            tiff.extend_from_slice(&kind.to_le_bytes());
            tiff.extend_from_slice(&count.to_le_bytes());
            tiff.extend_from_slice(&value.to_le_bytes());
        }
        tiff.extend_from_slice(&0u32.to_le_bytes());
        for _ in 0..per_pixel {
            tiff.extend_from_slice(&8u16.to_le_bytes());
        }
        for _ in 0..extras {
            tiff.extend_from_slice(&2u16.to_le_bytes());
        }
        tiff.extend_from_slice(samples);
        tiff
    }

    /// A valid 2x1 8-bit palette TIFF.
    fn palette_tiff() -> Vec<u8> {
        let colormap_offset = 8 + 2 + 8 * 12 + 4;
        let data_offset = colormap_offset + 768 * 2;
        let entries: [(u16, u16, u32, u32); 8] = [
            (256, 3, 1, 2),
            (257, 3, 1, 1),
            (258, 3, 1, 8),
            (259, 3, 1, 1),
            (262, 3, 1, 3),
            (273, 4, 1, data_offset as u32),
            (279, 4, 1, 2),
            (320, 3, 768, colormap_offset as u32),
        ];
        let mut tiff = b"II*\0\x08\0\0\0".to_vec();
        tiff.extend_from_slice(&(entries.len() as u16).to_le_bytes());
        for (tag, kind, count, value) in entries {
            tiff.extend_from_slice(&tag.to_le_bytes());
            tiff.extend_from_slice(&kind.to_le_bytes());
            tiff.extend_from_slice(&count.to_le_bytes());
            tiff.extend_from_slice(&value.to_le_bytes());
        }
        tiff.extend_from_slice(&0u32.to_le_bytes());
        tiff.extend_from_slice(&[0; 768 * 2]);
        tiff.extend_from_slice(&[0, 1]);
        tiff
    }

    #[test]
    fn a_cmyk_tiff_with_alpha_draws_with_the_colors_the_canvas_engine_gives_it() {
        let tiff = cmyka_tiff(2, 1, &[255, 0, 0, 0, 255, 0, 0, 0, 255, 128]);
        assert!(
            image::ImageReader::new(Cursor::new(&tiff))
                .with_guessed_format()
                .unwrap()
                .into_decoder()
                .is_err()
        );
        let mut budget = ImageBudget::default();
        let (rgba, size) = budget.decode_raster(&tiff).expect("decodes");
        assert_eq!((size.width(), size.height()), (2, 1));
        assert_eq!(rgba, [0, 255, 255, 255, 0, 0, 0, 128]);
        assert_eq!(budget.pixels, 2);
        assert_eq!(budget.bytes, 2 * 10 + 2 * 16);
    }

    #[test]
    fn a_transcoded_tiff_is_refused_when_the_slide_has_no_budget_left() {
        let tiff = cmyka_tiff(2, 1, &[0; 10]);
        let mut budget = ImageBudget {
            pixels: MAX_SLIDE_IMAGE_PIXELS - 1,
            ..ImageBudget::default()
        };
        assert!(budget.decode_raster(&tiff).is_none());
        assert_eq!(budget.pixels, MAX_SLIDE_IMAGE_PIXELS - 1);
        assert_eq!(budget.bytes, 0);
    }

    #[test]
    fn a_tiff_whose_decode_the_charge_cannot_bound_is_never_transcoded() {
        for (index, tiff) in [
            cmyka_tiff_tagged(2, 1, &[0; 10], 7, 5, &[]),
            cmyka_tiff_tagged(2, 1, &[0; 10], 6, 5, &[]),
            cmyka_tiff_tagged(
                2,
                1,
                &[0; 10],
                1,
                5,
                &[(322, 4, 1, 100_000_000), (323, 4, 1, 1)],
            ),
        ]
        .into_iter()
        .enumerate()
        {
            assert_eq!(
                ooxml_drawingml::media::tiff_transcode_cost(&tiff),
                None,
                "case {index}"
            );
            let mut budget = ImageBudget::default();
            assert!(budget.decode_raster(&tiff).is_none(), "case {index}");
            assert_eq!((budget.pixels, budget.bytes), (0, 0), "case {index}");
        }
    }

    #[test]
    fn a_palette_tiff_is_not_transcoded_since_its_color_map_is_unbounded() {
        assert_eq!(
            ooxml_drawingml::media::tiff_transcode_cost(&palette_tiff()),
            None
        );
    }

    #[test]
    fn a_tiff_with_more_samples_than_any_color_the_transcoder_converts_costs_nothing() {
        let tiff = cmyka_tiff_tagged(2, 1, &[0; 12], 1, 6, &[]);
        assert_eq!(ooxml_drawingml::media::tiff_transcode_cost(&tiff), None);
    }

    /// A 2x1 uncompressed 8-bit RGB TIFF with this compression tag.
    fn rgb_tiff(compression: u16) -> Vec<u8> {
        let entries: [(u16, u16, u32, u32); 9] = [
            (256, 3, 1, 2),
            (257, 3, 1, 1),
            (258, 3, 3, 122),
            (259, 3, 1, u32::from(compression)),
            (262, 3, 1, 2),
            (273, 4, 1, 128),
            (277, 3, 1, 3),
            (278, 3, 1, 1),
            (279, 4, 1, 6),
        ];
        let mut tiff = b"II*\0\x08\0\0\0".to_vec();
        tiff.extend_from_slice(&(entries.len() as u16).to_le_bytes());
        for (tag, kind, count, value) in entries {
            tiff.extend_from_slice(&tag.to_le_bytes());
            tiff.extend_from_slice(&kind.to_le_bytes());
            tiff.extend_from_slice(&count.to_le_bytes());
            tiff.extend_from_slice(&value.to_le_bytes());
        }
        tiff.extend_from_slice(&0u32.to_le_bytes());
        for _ in 0..3 {
            tiff.extend_from_slice(&8u16.to_le_bytes());
        }
        tiff.extend_from_slice(&[0; 6]);
        tiff
    }

    /// A 2x1 TIFF whose strip is a real JPEG of those pixels.
    fn jpeg_tiff() -> Vec<u8> {
        let mut jpeg = Vec::new();
        image::codecs::jpeg::JpegEncoder::new(&mut jpeg)
            .encode(
                &[255, 0, 0, 0, 255, 0],
                2,
                1,
                image::ExtendedColorType::Rgb8,
            )
            .unwrap();
        let entries: [(u16, u16, u32, u32); 9] = [
            (256, 3, 1, 2),
            (257, 3, 1, 1),
            (258, 3, 3, 122),
            (259, 3, 1, 7),
            (262, 3, 1, 2),
            (273, 4, 1, 128),
            (277, 3, 1, 3),
            (278, 3, 1, 1),
            (279, 4, 1, jpeg.len() as u32),
        ];
        let mut tiff = b"II*\0\x08\0\0\0".to_vec();
        tiff.extend_from_slice(&(entries.len() as u16).to_le_bytes());
        for (tag, kind, count, value) in entries {
            tiff.extend_from_slice(&tag.to_le_bytes());
            tiff.extend_from_slice(&kind.to_le_bytes());
            tiff.extend_from_slice(&count.to_le_bytes());
            tiff.extend_from_slice(&value.to_le_bytes());
        }
        tiff.extend_from_slice(&0u32.to_le_bytes());
        for _ in 0..3 {
            tiff.extend_from_slice(&8u16.to_le_bytes());
        }
        tiff.extend_from_slice(&jpeg);
        tiff
    }

    /// Proves the decoder would draw it, so a refusal comes from the check.
    fn opens_without_the_check(tiff: &[u8]) -> bool {
        image::ImageReader::new(Cursor::new(tiff))
            .with_guessed_format()
            .unwrap()
            .decode()
            .is_ok()
    }

    #[test]
    fn a_tiff_whose_decode_its_size_does_not_bound_is_never_opened() {
        assert!(ImageBudget::default().decode_raster(&rgb_tiff(1)).is_some());
        let tiff = jpeg_tiff();
        assert!(opens_without_the_check(&tiff));
        let mut budget = ImageBudget::default();
        assert!(budget.decode_raster(&tiff).is_none());
        assert_eq!((budget.pixels, budget.bytes), (0, 0));
    }

    #[test]
    fn a_tiff_neither_decoder_can_read_stays_unavailable() {
        let mut truncated = cmyka_tiff(2, 1, &[0; 10]);
        truncated.truncate(truncated.len() - 4);
        assert!(ImageBudget::default().decode_raster(&truncated).is_none());
        assert!(
            ImageBudget::default()
                .decode_raster(b"II*\0garbage")
                .is_none()
        );
        assert!(
            ImageBudget::default()
                .decode_raster(b"not an image")
                .is_none()
        );
    }

    #[test]
    fn line_ends_paint_all_ooxml_kinds_across_directions_and_flips() {
        let fonts = FontStore::new();
        let images = AssetMap::new();
        let render = |head: Option<&str>,
                      tail: Option<&str>,
                      flip_h: bool,
                      geometry: &str,
                      h: f32| {
            let mut list = empty_list(220.0, 120.0);
            let make_end = |kind: &str| StrokeEnd {
                kind: kind.to_owned(),
                width: 18.0,
                length: 18.0,
            };
            list.primitives.push(Primitive::Shape {
                clip: None,
                even_odd: false,
                shadow: None,
                object_id: 1,
                shape_id: None,
                name: "connector".into(),
                x: 40.0,
                y: 60.0,
                w: 140.0,
                h,
                geometry: geometry.into(),
                adjust_values: Default::default(),
                path: ooxml_drawingml::preset_geometry_to_path(geometry, &Default::default(), 2.0)
                    .unwrap(),
                geometry_fallback: false,
                fill: None,
                stroke: Some(SlideStroke {
                    join: None,
                    color: "#DC2626".into(),
                    width: 2.0,
                    dashed: false,
                    dash_style: None,
                    head_end: head.map(make_end),
                    tail_end: tail.map(make_end),
                    paint: None,
                }),
                transform: SlideTransform {
                    flip_h,
                    ..SlideTransform::default()
                },
            });
            let resources = RenderResources::new(&fonts, &images);
            let options = RenderOptions {
                background: Background::Transparent,
                ..RenderOptions::default()
            };
            let rendered = render_slide(&list, &resources, &options).unwrap();
            Pixmap::decode_png(&rendered.bytes).unwrap()
        };

        let plain = render(None, None, false, "line", 0.0);
        assert_eq!(plain.pixel(170, 54).unwrap().alpha(), 0);
        for kind in ["triangle", "stealth", "arrow", "diamond", "oval"] {
            let with_tail = render(None, Some(kind), false, "line", 0.0);
            let diff_right = (160..200)
                .flat_map(|x| (45..76).map(move |y| (x, y)))
                .filter(|&(x, y)| with_tail.pixel(x, y) != plain.pixel(x, y))
                .count();
            assert!(diff_right > 10, "{kind} tail end drew no arrowhead pixels");

            let flipped = render(None, Some(kind), true, "line", 0.0);
            let diff_left = (20..60)
                .flat_map(|x| (45..76).map(move |y| (x, y)))
                .filter(|&(x, y)| flipped.pixel(x, y) != plain.pixel(x, y))
                .count();
            assert!(
                diff_left > 10,
                "{kind} flipped tail end drew no pixels at left tip"
            );

            let both = render(Some(kind), Some(kind), false, "bentConnector3", 30.0);
            let plain_bent = render(None, None, false, "bentConnector3", 30.0);
            assert_ne!(
                both.data(),
                plain_bent.data(),
                "{kind} bent connector ends missing"
            );
        }
    }

    #[test]
    fn preset_dash_patterns_use_line_width_units() {
        let presets: &[(&str, &[f32])] = &[
            ("sysDot", &[1.0, 1.0]),
            ("dot", &[1.0, 3.0]),
            ("sysDash", &[3.0, 1.0]),
            ("dash", &[4.0, 3.0]),
            ("lgDash", &[8.0, 3.0]),
            ("sysDashDot", &[3.0, 1.0, 1.0, 1.0]),
            ("dashDot", &[4.0, 3.0, 1.0, 3.0]),
            ("lgDashDot", &[8.0, 3.0, 1.0, 3.0]),
            ("sysDashDotDot", &[3.0, 1.0, 1.0, 1.0, 1.0, 1.0]),
            ("lgDashDotDot", &[8.0, 3.0, 1.0, 3.0, 1.0, 3.0]),
            ("dashDotDot", &[3.0, 1.0, 1.0, 1.0, 1.0, 1.0]),
        ];
        let mut stroke = SlideStroke {
            color: "#000000".into(),
            width: 1.0,
            dashed: true,
            dash_style: None,
            paint: None,
            join: None,
            head_end: None,
            tail_end: None,
        };
        for (width, legacy) in [(1.0, vec![3.0, 2.0]), (3.0, vec![6.0, 3.0])] {
            stroke.width = width;
            stroke.dash_style = None;
            assert_eq!(stroke_dash_pattern(&stroke), Some(legacy));
            stroke.dash_style = Some("solid".into());
            assert_eq!(stroke_dash_pattern(&stroke), None);
            for &(style, units) in presets {
                stroke.dash_style = Some(style.into());
                let expected = units.iter().map(|unit| unit * width).collect();
                assert_eq!(
                    stroke_dash_pattern(&stroke),
                    Some(expected),
                    "{style} at width {width}"
                );
            }
        }
    }

    #[test]
    fn preset_dash_styles_render_distinct_stroke_patterns() {
        let fonts = FontStore::new();
        let images = AssetMap::new();
        let row_alphas = |dash_style: Option<&str>| {
            let mut list = empty_list(240.0, 40.0);
            list.primitives.push(Primitive::Shape {
                clip: None,
                even_odd: false,
                shadow: None,
                object_id: 1,
                shape_id: None,
                name: "dashed".into(),
                x: 20.0,
                y: 20.0,
                w: 200.0,
                h: 0.0,
                geometry: "line".into(),
                adjust_values: Default::default(),
                path: ooxml_drawingml::preset_geometry_to_path("line", &Default::default(), 2.0)
                    .unwrap(),
                geometry_fallback: false,
                fill: None,
                stroke: Some(SlideStroke {
                    join: None,
                    color: "#000000".into(),
                    width: 4.0,
                    dashed: dash_style.is_some(),
                    dash_style: dash_style.map(str::to_owned),
                    head_end: None,
                    tail_end: None,
                    paint: None,
                }),
                transform: SlideTransform::default(),
            });
            let resources = RenderResources::new(&fonts, &images);
            let options = RenderOptions {
                background: Background::Transparent,
                ..RenderOptions::default()
            };
            let rendered = render_slide(&list, &resources, &options).unwrap();
            let pixmap = Pixmap::decode_png(&rendered.bytes).unwrap();
            (24..216)
                .map(|x| pixmap.pixel(x, 20).unwrap().alpha() > 128)
                .collect::<Vec<_>>()
        };

        let solid = row_alphas(None);
        let dot = row_alphas(Some("dot"));
        let dash = row_alphas(Some("dash"));
        let lg_dash = row_alphas(Some("lgDash"));
        let dash_dot = row_alphas(Some("dashDot"));

        assert!(solid.iter().all(|&on| on));
        for pattern in [&dot, &dash, &lg_dash, &dash_dot] {
            assert!(pattern.iter().any(|&on| on) && pattern.iter().any(|&on| !on));
        }
        assert_ne!(dot, dash);
        assert_ne!(dash, lg_dash);
        assert_ne!(dash, dash_dot);
        assert_ne!(dot, dash_dot);
    }

    #[test]
    fn clearing_existing_arrowheads_removes_head_and_tail_pixels_live_and_reopened() {
        let fixture = include_bytes!("../../pptx-render/tests/fixtures/line-ends.pptx");
        let font = include_bytes!("../../ooxml-text/tests/fonts/LiberationSans-Regular.ttf");
        let mut fonts = FontStore::new();
        fonts.register(font.to_vec()).unwrap();
        let images = AssetMap::new();
        let resources = RenderResources::new(&fonts, &images);

        let rasterize = |session: &pptx_edit::DeckSession| {
            let mut renderer = pptx_render::SlideRenderer::new();
            renderer.register_font("Arial", false, false, font).unwrap();
            let list = renderer
                .layout_slide(session.package(), &session.snapshot().unwrap(), 0)
                .unwrap()
                .display_list;
            let bounds = list
                .primitives
                .iter()
                .find_map(|primitive| match primitive {
                    Primitive::Shape {
                        name, x, y, w, h, ..
                    } if name == "default-medium" => Some((*x, *y, *w, *h)),
                    _ => None,
                })
                .unwrap();
            let png = render_png(&list, &resources).unwrap();
            let pixmap = Pixmap::decode_png(&png).unwrap();
            (bounds, png, pixmap)
        };

        let session = pptx_edit::DeckSession::open(fixture, 910).unwrap();
        let snapshot = session.snapshot().unwrap();
        let slide = &snapshot.slides[0];
        let target = slide
            .shapes
            .iter()
            .find(|shape| shape.name == "default-medium")
            .unwrap();

        let ((x, y, w, _h), _, before_pixels) = rasterize(&session);
        let is_blue_ink = |pixmap: &Pixmap, px: u32, py: u32| {
            let pixel = pixmap.pixel(px, py).unwrap();
            pixel.blue() > 180 && pixel.red() < 120
        };
        let wing_ink = |pixmap: &Pixmap, x_start: u32, x_end: u32| -> usize {
            let cy = y.round() as u32;
            let ys = (cy.saturating_sub(7)..=cy.saturating_sub(3)).chain(cy + 3..=cy + 7);
            ys.flat_map(|py| (x_start..x_end).map(move |px| (px, py)))
                .filter(|&(px, py)| is_blue_ink(pixmap, px, py))
                .count()
        };
        let head_range = (x.round() as u32, x.round() as u32 + 16);
        let tail_range = ((x + w).round() as u32 - 16, (x + w).round() as u32);
        let mid_x = (x + w / 2.0).round() as u32;
        let mid_y = y.round() as u32;

        assert!(is_blue_ink(&before_pixels, mid_x, mid_y));
        assert!(
            wing_ink(&before_pixels, head_range.0, head_range.1) > 10,
            "expected head arrowhead pixels before clearing"
        );
        assert!(
            wing_ink(&before_pixels, tail_range.0, tail_range.1) > 10,
            "expected tail arrowhead pixels before clearing"
        );

        let none_end = pptx_edit::LineEnd {
            end_type: "none".to_owned(),
            width: None,
            length: None,
        };
        session
            .set_shape_stroke(
                &pptx_edit::EditCtx::local("test"),
                &slide.id,
                &target.id,
                &pptx_edit::ShapeStroke {
                    head_end: Some(none_end.clone()),
                    tail_end: Some(none_end),
                    ..pptx_edit::ShapeStroke::default()
                },
            )
            .unwrap();

        let (_, live_png, live_pixels) = rasterize(&session);
        assert!(is_blue_ink(&live_pixels, mid_x, mid_y));
        assert_eq!(
            wing_ink(&live_pixels, head_range.0, head_range.1),
            0,
            "cleared headEnd remained visible in live raster"
        );
        assert_eq!(
            wing_ink(&live_pixels, tail_range.0, tail_range.1),
            0,
            "cleared tailEnd remained visible in live raster"
        );

        let saved = session.save().unwrap();
        let reopened = pptx_edit::DeckSession::open(&saved, 911).unwrap();
        let (_, reopened_png, reopened_pixels) = rasterize(&reopened);
        assert!(is_blue_ink(&reopened_pixels, mid_x, mid_y));
        assert_eq!(wing_ink(&reopened_pixels, head_range.0, head_range.1), 0);
        assert_eq!(wing_ink(&reopened_pixels, tail_range.0, tail_range.1), 0);
        assert_eq!(live_png, reopened_png);

        assert_eq!(
            stroke_end_reach(Some(&StrokeEnd {
                kind: "none".to_owned(),
                width: 20.0,
                length: 20.0,
            })),
            0.0
        );
    }

    /// A 240 x 120 photo, red, green, blue and yellow by quarters, with the given camera tag.
    fn photo(orientation: u8) -> Vec<u8> {
        let mut bytes = include_bytes!("../../ooxml-raster/tests/fixtures/quarters.jpg").to_vec();
        bytes[30] = orientation;
        bytes
    }

    /// The quarters of a box around the middle of a 200 x 200 page, read row by row.
    fn quarters(page: &[u8], width: u32, height: u32) -> String {
        let page = image::load_from_memory(page).unwrap().into_rgba8();
        let at = |x: u32, y: u32| {
            let [red, green, blue, _] = page.get_pixel(x, y).0;
            match (red > 128, green > 128, blue > 128) {
                (true, true, false) => 'Y',
                (true, false, false) => 'R',
                (false, true, false) => 'G',
                (false, false, true) => 'B',
                _ => '?',
            }
        };
        let (left, right) = (100 - width / 4, 100 + width / 4);
        let (top, bottom) = (100 - height / 4, 100 + height / 4);
        [
            at(left, top),
            at(right, top),
            at(left, bottom),
            at(right, bottom),
        ]
        .iter()
        .collect()
    }

    /// Camera tag, box, rotation, and the quarters Word and Excel show, except where the box
    /// stands and the stored photo lies.
    const PHOTOS: [(u8, u32, u32, f32, &str); 17] = [
        (1, 120, 60, 0.0, "RGBY"),
        (1, 120, 60, 90.0, "BRYG"),
        (6, 120, 60, 0.0, "RGBY"),
        (6, 120, 60, 90.0, "BRYG"),
        (8, 120, 60, 270.0, "GYRB"),
        (3, 120, 60, 180.0, "YBGR"),
        (3, 120, 60, 0.0, "RGBY"),
        (6, 120, 100, 0.0, "RGBY"),
        (6, 60, 100, 0.0, "BRYG"),
        (3, 60, 120, 0.0, "RGBY"),
        (5, 60, 120, 0.0, "RBGY"),
        (6, 60, 120, 0.0, "BRYG"),
        (7, 60, 120, 0.0, "YGBR"),
        (8, 60, 120, 0.0, "GYRB"),
        (6, 60, 120, 90.0, "YBGR"),
        (6, 60, 120, 180.0, "GYRB"),
        (6, 60, 120, 270.0, "RGBY"),
    ];

    fn photo_slide(orientation: u8, w: u32, h: u32, rotation_deg: f32, crop: ImageCrop) -> Vec<u8> {
        let bytes = photo(orientation);
        let fonts = FontStore::new();
        let images = AssetMap::from([("photo", bytes.as_slice())]);
        let mut list = empty_list(200.0, 200.0);
        list.primitives.push(Primitive::Image {
            destination: None,
            tile: None,
            geometry_fallback: false,
            object_id: 1,
            shape_id: None,
            name: "photo".into(),
            x: 100.0 - w as f32 / 2.0,
            y: 100.0 - h as f32 / 2.0,
            w: w as f32,
            h: h as f32,
            asset_id: Some("photo".into()),
            effects: Vec::new(),
            crop,
            path: None,
            stroke: None,
            shadow: None,
            transform: SlideTransform {
                rotation_deg,
                ..SlideTransform::default()
            },
        });
        let resources = resources(&fonts, &images);
        render_slide(&list, &resources, &RenderOptions::default())
            .unwrap()
            .bytes
    }

    #[test]
    fn a_photo_is_turned_by_its_box_and_not_by_its_camera_tag() {
        for (orientation, w, h, rotation, expected) in PHOTOS {
            let slide = photo_slide(orientation, w, h, rotation, ImageCrop::default());
            let (w, h) = if rotation % 180.0 == 0.0 {
                (w, h)
            } else {
                (h, w)
            };
            assert_eq!(
                quarters(&slide, w, h),
                expected,
                "{orientation} {w}x{h} {rotation}"
            );
        }
    }

    #[test]
    fn a_photo_shown_upright_keeps_the_crop_of_its_box() {
        let crop = ImageCrop {
            top: 0.5,
            ..ImageCrop::default()
        };
        assert_eq!(quarters(&photo_slide(6, 60, 60, 0.0, crop), 60, 60), "YGYG");
    }
}

#[cfg(test)]
mod shared_helper_tests {
    use super::*;

    #[test]
    fn color_keeps_hex_and_transparent_grammar() {
        for value in ["#abc", "#abcd", "#abcdef", "#abcdef01", "TRANSPARENT"] {
            assert!(parse_color(value).is_ok());
        }
        for value in ["rgba(1,2,3,0.5)", "rgb(1,2,3)", "#ggg", "red"] {
            assert_eq!(parse_color(value), Err(format!("bad color: {value}")));
        }
    }

    #[test]
    fn empty_geometry_stays_absent() {
        assert!(geometry_path(&[], 1.0, 2.0, 3.0, 4.0).is_none());
    }
}
