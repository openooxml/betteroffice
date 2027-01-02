//! Native DOCX display-list raster backend.

#[cfg(target_arch = "wasm32")]
compile_error!("betteroffice-docx-raster is server-side only");

mod font;
#[cfg(feature = "pdf")]
mod pdf_raster;
mod shadow;

pub use font::{GlyphCache, measure_text};
#[cfg(feature = "pdf")]
#[doc(hidden)]
pub use pdf_raster::PdfPictureRaster;

use std::collections::{BTreeMap, HashMap};
use std::hash::{BuildHasher, Hasher};
use std::io::Cursor;
use std::rc::Rc;
use std::sync::Arc;
use std::sync::atomic::{AtomicU64, Ordering};

use base64::Engine as _;
use docx_layout::display_list::{
    DecorationPrimitive, DisplayBorderStyle, DisplayList, DisplayPage, DocAttrs, ImagePrimitive,
    LinePrimitive, PageBorderPrimitive, PageBorderSide, PageBorderZOrder, Primitive, RectPrimitive,
    RevisionKind, ShapePathCommand, ShapePrimitive,
};
use docx_layout::skipped_effects::{PrimitiveAt, Region};
use docx_layout::text_placement::FontSpecCache;
use ooxml_drawingml::camera::QuarterTurn;
use ooxml_raster::downscale::MAX_PAGE_REDUCED_PIXELS;
use ooxml_raster::svg;
use ooxml_raster::{
    clip_dashed_polyline, clipped_dash_outline, encode_png, parse_css_color, stroke_path_length,
};
use ooxml_text::FontStore;
use serde_json::{Number, Value};
use tiny_skia::{
    Color, FillRule, FilterQuality, GradientStop, IntRect, IntSize, LineCap, LineJoin,
    LinearGradient, Mask, Paint, Path, PathBuilder, Pixmap, PixmapPaint, Point, RadialGradient,
    Rect, SpreadMode, Stroke, StrokeDash, Transform,
};

use font::PaintContext;

pub use docx_layout::text_placement::FontChains;

/// Embedded image bytes keyed by display-list relationship ID.
pub type ImageMap = HashMap<String, Vec<u8>>;

/// One decoded image, at twice the surface a page may allocate.
pub const MAX_IMAGE_PIXELS: u64 = 33_554_432;
/// Every image decoded for one page, at four times that surface.
pub const MAX_PAGE_IMAGE_PIXELS: u64 = 67_108_864;
/// Render work all of one page's SVG and metafile pictures may spend
/// together: twice what one picture may.
pub const MAX_PAGE_SVG_WORK: u64 = 2 * svg::MAX_SVG_RENDER_WORK;
/// One decoded image's source buffer plus the pixmap it converts to, at
/// [`MAX_IMAGE_PIXELS`] of RGBA8. A deeper source costs more per pixel, so
/// pixels alone do not bound the memory a decode needs.
pub const MAX_IMAGE_BYTES: u64 = 268_435_456;
/// The same, summed across every image one page decodes.
pub const MAX_PAGE_IMAGE_BYTES: u64 = 536_870_912;
/// One `data:` payload, matching the bytes a facade registers for a
/// relationship id.
pub const MAX_DATA_URL_BYTES: u64 = 33_554_432;
/// One rendered page's longest side.
pub const MAX_PAGE_DIM: u32 = 16_384;
/// One rendered page's surface.
pub const MAX_PAGE_PIXELS: u64 = 16_777_216;
/// Scratch one page render may allocate for crop masks, clip surfaces and
/// generated paths, per pixel of the page being drawn. A mask and a clip
/// surface are both page-sized, so the page is what their cost scales with:
/// the crop-mask cache accounts for 8 of these bytes, a clip surface 5, the one
/// mask live outside the cache 1, and generated paths the rest.
pub const MAX_PAGE_SCRATCH_BYTES_PER_PIXEL: u64 = 32;
/// The floor under that, so a small page still affords its clips and paths.
pub const MIN_PAGE_SCRATCH_BYTES: u64 = 33_554_432;
/// Glyphs one page render may paint across every run on it.
pub const MAX_PAGE_GLYPHS: u64 = 1_000_000;

const MASK_BYTES_PER_PIXEL: u64 = 1;
const CLIP_BYTES_PER_PIXEL: u64 = 5;
// Keeps the affordable wave step count under f32 stagnation: raising the scratch
// budget per pixel or lowering this turns `paint_wave`'s loop into a hang.
#[doc(hidden)]
pub const PATH_SEGMENT_BYTES: u64 = 40;
const MAX_CACHED_CROP_MASKS: usize = 16;
const MAX_CACHED_CROP_MASK_BYTES_PER_PIXEL: u64 = 8;
const CLIP_SURFACE_SLACK: u64 = 4;
/// Decoded-pixel cap for one export's [`ImageCache`], at RGBA8.
pub const MAX_IMAGE_CACHE_BYTES: u64 = 268_435_456;
/// Bookkeeping one cached image costs beyond its pixels.
const IMAGE_CACHE_ENTRY_BYTES: u64 = 128;
/// Process-monotonic decode counter for benchmarks and cache tests.
#[doc(hidden)]
pub static IMAGE_DECODE_COUNT: AtomicU64 = AtomicU64::new(0);

/// The part whose relationships own a display-list relationship id.
#[derive(Clone, Copy, Debug, PartialEq, Eq)]
pub enum ImageScope<'a> {
    /// `word/document.xml`.
    Body,
    /// A header or footer part, named by its `HfRegion` `r_id`.
    HeaderFooter(&'a str),
    /// `word/footnotes.xml` or `word/endnotes.xml`.
    Notes(NoteKind),
}

/// The notes part a `NoteRegion` belongs to. The display list leaves `kind`
/// out for footnotes.
#[derive(Clone, Copy, Debug, PartialEq, Eq)]
pub enum NoteKind {
    Footnote,
    Endnote,
}

impl NoteKind {
    fn from_region(kind: Option<&str>) -> Self {
        match kind {
            Some("endnote") => Self::Endnote,
            _ => Self::Footnote,
        }
    }
}

/// Separates a scope from the relationship id it owns.
const SCOPE_SEPARATOR: char = '\u{1f}';

/// Part-scoped [`ImageMap`] key. A header and the body can both use `rId9` for
/// different media, so bytes are keyed by owning part and resolve in that part
/// alone.
pub fn scoped_image_key(scope: ImageScope<'_>, rel_id: &str) -> String {
    match scope {
        ImageScope::Body => format!("{SCOPE_SEPARATOR}{rel_id}"),
        ImageScope::HeaderFooter(part) => format!("hf:{part}{SCOPE_SEPARATOR}{rel_id}"),
        ImageScope::Notes(NoteKind::Footnote) => format!("footnotes{SCOPE_SEPARATOR}{rel_id}"),
        ImageScope::Notes(NoteKind::Endnote) => format!("endnotes{SCOPE_SEPARATOR}{rel_id}"),
    }
}

/// Shared resources used by layout and rasterization.
pub struct RenderResources<'a> {
    pub fonts: &'a FontStore,
    pub font_chains: &'a FontChains,
    pub images: &'a ImageMap,
}

impl<'a> RenderResources<'a> {
    /// Creates a render resource view.
    pub fn new(fonts: &'a FontStore, font_chains: &'a FontChains, images: &'a ImageMap) -> Self {
        Self {
            fonts,
            font_chains,
            images,
        }
    }
}

/// Why a picture was replaced by a placeholder.
#[derive(Clone, Copy, Debug, PartialEq, Eq)]
pub enum PictureReason {
    Missing,
    Unsupported,
    DecodeFailed,
    Metafile,
    TooLarge,
    Budget,
}

impl PictureReason {
    /// The stable report name.
    pub fn as_str(self) -> &'static str {
        match self {
            Self::Missing => "missing",
            Self::Unsupported => "unsupported",
            Self::DecodeFailed => "decode-failed",
            Self::Metafile => "metafile",
            Self::TooLarge => "too-large",
            Self::Budget => "budget",
        }
    }
}

/// A picture reference replaced by a placeholder and any known limit.
#[derive(Debug, Clone, PartialEq, Eq)]
pub struct SkippedPicture {
    pub id: String,
    pub reason: PictureReason,
    pub limit: Option<u64>,
    pub actual: Option<u64>,
    pub unit: Option<&'static str>,
    /// The primitive that drew the placeholder.
    pub at: PrimitiveAt,
}

#[derive(Clone, Copy)]
struct PictureFailure {
    reason: PictureReason,
    limit: Option<u64>,
    actual: Option<u64>,
    unit: Option<&'static str>,
}

impl PictureFailure {
    fn new(reason: PictureReason) -> Self {
        Self {
            reason,
            limit: None,
            actual: None,
            unit: None,
        }
    }

    fn limited(reason: PictureReason, limit: u64, actual: u64, unit: &'static str) -> Self {
        Self {
            reason,
            limit: Some(limit),
            actual: Some(actual),
            unit: Some(unit),
        }
    }
}

type ImageOutcome = Result<Arc<DecodedPicture>, PictureFailure>;

/// A picture's pixels as stored, the size it has in its file where they are
/// fewer or more, and the quarter turn its camera noted.
struct DecodedPicture {
    pixmap: Pixmap,
    intrinsic: Option<(f32, f32)>,
    quarter_turn: Option<QuarterTurn>,
}

impl std::ops::Deref for DecodedPicture {
    type Target = Pixmap;

    fn deref(&self) -> &Pixmap {
        &self.pixmap
    }
}

/// A rendered page and the pictures and effects this backend could not draw.
#[derive(Debug, Clone, PartialEq, Eq)]
pub struct RenderedPage {
    pub bytes: Vec<u8>,
    pub skipped_images: usize,
    pub skipped_pictures: Vec<SkippedPicture>,
    pub skipped_effects: BTreeMap<String, usize>,
    /// Stand-in faces drawn for requested families; filled by the facade.
    pub substitutions: Vec<betteroffice_fonts::FontSubstitution>,
}

/// Renders one display-list page to deterministic PNG bytes.
pub fn render_png(
    display_list: &DisplayList,
    page_ordinal: usize,
    resources: &RenderResources<'_>,
) -> Result<Vec<u8>, String> {
    render_page(display_list, page_ordinal, resources).map(|page| page.bytes)
}

/// Renders one display-list page, reporting the image references it skipped.
/// Each call starts from a fresh glyph cache; pass a shared one to
/// [`render_page_cached`] when rendering many pages of one export.
pub fn render_page(
    display_list: &DisplayList,
    page_ordinal: usize,
    resources: &RenderResources<'_>,
) -> Result<RenderedPage, String> {
    render_page_cached(
        display_list,
        page_ordinal,
        resources,
        &mut GlyphCache::default(),
        &mut ImageCache::default(),
    )
}

/// Renders one display-list page into caches shared across an export's renders.
pub fn render_page_cached(
    display_list: &DisplayList,
    page_ordinal: usize,
    resources: &RenderResources<'_>,
    glyphs: &mut GlyphCache,
    images: &mut ImageCache,
) -> Result<RenderedPage, String> {
    render_page_cached_scaled(display_list, page_ordinal, resources, glyphs, images, 1.0)
}

pub fn render_page_cached_scaled(
    display_list: &DisplayList,
    page_ordinal: usize,
    resources: &RenderResources<'_>,
    glyphs: &mut GlyphCache,
    images: &mut ImageCache,
    scale: f32,
) -> Result<RenderedPage, String> {
    if !scale.is_finite() || scale <= 0.0 {
        return Err("scale must be finite and positive".to_owned());
    }
    let page = display_list
        .pages
        .get(page_ordinal)
        .ok_or_else(|| format!("page ordinal {page_ordinal} is out of range"))?;
    let width = scaled_page_dimension(&page.width, "page width", scale)?;
    let height = scaled_page_dimension(&page.height, "page height", scale)?;
    validate_page_surface(width, height)?;
    let mut pixmap = Pixmap::new(width, height).ok_or_else(|| "invalid pixmap size".to_string())?;
    pixmap.fill(Color::WHITE);
    let mut renderer = Renderer::new(width, height, glyphs, images);
    renderer.scratch.images.fonts = Some(resources.fonts);
    renderer.scale = scale;
    renderer.paint_page(&mut pixmap, page, resources)?;
    Ok(RenderedPage {
        bytes: encode_png(pixmap, width, height)?,
        skipped_images: renderer.scratch.images.skipped,
        skipped_pictures: renderer.scratch.images.pictures,
        skipped_effects: renderer.scratch.skipped,
        substitutions: Vec::new(),
    })
}

#[derive(Clone, Copy, Debug, PartialEq)]
pub(crate) struct FRect {
    x: f32,
    y: f32,
    w: f32,
    h: f32,
}

/// What one page render may spend beyond the page surface itself. Masks, clip
/// surfaces and generated paths are charged in the bytes they are about to
/// allocate, which is the one unit they share; glyphs keep their own counter,
/// since a glyph costs its rasterization rather than its footprint. Both are
/// charged before the allocation, so a page cannot overspend and then refuse.
///
/// A surface is held rather than consumed: one clip surface and one crop-mask
/// cache are alive at a time, so they are charged their high-water mark and
/// refilling one allocates nothing further. A generated path is charged every
/// time it is built, because one primitive expands into an unbounded one.
pub(crate) struct PageBudget {
    scratch: u64,
    limit: u64,
    masks: u64,
    clips: u64,
    glyphs: u64,
}

impl PageBudget {
    fn new(width: u32, height: u32) -> Self {
        let limit = u64::from(width)
            .saturating_mul(u64::from(height))
            .saturating_mul(MAX_PAGE_SCRATCH_BYTES_PER_PIXEL)
            .max(MIN_PAGE_SCRATCH_BYTES);
        Self {
            scratch: 0,
            limit,
            masks: 0,
            clips: 0,
            glyphs: 0,
        }
    }

    fn charge_scratch(&mut self, bytes: u64) -> Result<(), String> {
        let spent = self.scratch.saturating_add(bytes);
        if spent > self.limit {
            return Err(format!(
                "page exceeds its {} byte render work budget",
                self.limit
            ));
        }
        self.scratch = spent;
        Ok(())
    }

    /// Charges the growth of a held surface, leaving what it already cost
    /// charged once.
    fn charge_high_water(&mut self, held: u64, bytes: u64) -> Result<u64, String> {
        let growth = bytes.saturating_sub(held);
        if growth == 0 {
            return Ok(held);
        }
        self.charge_scratch(growth)?;
        Ok(bytes)
    }

    fn charge_masks(&mut self, bytes: u64) -> Result<(), String> {
        self.masks = self.charge_high_water(self.masks, bytes)?;
        Ok(())
    }

    fn charge_clips(&mut self, bytes: u64) -> Result<(), String> {
        self.clips = self.charge_high_water(self.clips, bytes)?;
        Ok(())
    }

    fn charge_path(&mut self, segments: u64) -> Result<(), String> {
        self.charge_scratch(segments.saturating_mul(PATH_SEGMENT_BYTES))
    }

    fn charge_clipped_dash(
        &mut self,
        length: f32,
        dash: &[f32],
        mut phase: f32,
    ) -> Result<(), String> {
        if !length.is_finite() {
            return self.charge_path(u64::MAX);
        }
        let mut remaining = f64::from(length);
        for (index, &interval) in dash.iter().enumerate().cycle() {
            if remaining <= 0.0 {
                break;
            }
            if phase > interval || (phase == interval && interval > 0.0) {
                phase -= interval;
                continue;
            }
            if index.is_multiple_of(2) {
                self.charge_path(1)?;
            }
            remaining -= f64::from(interval - phase);
            phase = 0.0;
        }
        Ok(())
    }

    pub(crate) fn charge_glyphs(&mut self, glyphs: u64) -> Result<(), String> {
        self.glyphs = self.glyphs.saturating_add(glyphs);
        if self.glyphs > MAX_PAGE_GLYPHS {
            return Err(format!(
                "page exceeds the {MAX_PAGE_GLYPHS} painted glyph budget"
            ));
        }
        Ok(())
    }
}

/// The geometry a crop mask was filled for. A mask covers the whole page
/// whatever it crops, so identical geometry has to reuse one.
#[derive(Clone, Copy, PartialEq, Eq)]
struct CropMaskKey {
    size: (u32, u32),
    frame: [u32; 4],
    transform: [u32; 6],
}

impl CropMaskKey {
    fn new(pixmap: &Pixmap, frame: FRect, transform: Transform) -> Self {
        Self {
            size: (pixmap.width(), pixmap.height()),
            frame: [
                frame.x.to_bits(),
                frame.y.to_bits(),
                frame.w.to_bits(),
                frame.h.to_bits(),
            ],
            transform: [
                transform.sx.to_bits(),
                transform.kx.to_bits(),
                transform.ky.to_bits(),
                transform.sy.to_bits(),
                transform.tx.to_bits(),
                transform.ty.to_bits(),
            ],
        }
    }
}

/// Filled crop masks, most recently used first. A page walks its geometries in
/// whatever order the display list lists them, so a cache that evicts by age of
/// insertion drops the entry a round-robin is about to ask for again.
struct MaskCache {
    entries: Vec<(CropMaskKey, Rc<Mask>)>,
    bytes: u64,
    limit: u64,
}

impl MaskCache {
    fn new(width: u32, height: u32) -> Self {
        Self {
            entries: Vec::new(),
            bytes: 0,
            limit: u64::from(width)
                .saturating_mul(u64::from(height))
                .saturating_mul(MAX_CACHED_CROP_MASK_BYTES_PER_PIXEL),
        }
    }

    fn take(&mut self, key: CropMaskKey) -> Option<Rc<Mask>> {
        let index = self.entries.iter().position(|(cached, _)| *cached == key)?;
        let entry = self.entries.remove(index);
        let mask = entry.1.clone();
        self.entries.insert(0, entry);
        Some(mask)
    }

    fn remember(&mut self, key: CropMaskKey, mask: Rc<Mask>, bytes: u64) {
        if bytes > self.limit {
            return;
        }
        self.entries.insert(0, (key, mask));
        self.bytes += bytes;
        while self.entries.len() > MAX_CACHED_CROP_MASKS || self.bytes > self.limit {
            let Some((key, _)) = self.entries.pop() else {
                break;
            };
            self.bytes = self
                .bytes
                .saturating_sub(mask_bytes(key.size.0, key.size.1));
        }
    }
}

fn mask_bytes(width: u32, height: u32) -> u64 {
    u64::from(width)
        .saturating_mul(u64::from(height))
        .saturating_mul(MASK_BYTES_PER_PIXEL)
}

/// Everything one page render accumulates: the caches that keep repeated work
/// from repeating, and the budget that bounds the work left over.
struct Scratch<'k> {
    glyphs: &'k mut GlyphCache,
    specs: FontSpecCache,
    images: PageImages<'k>,
    masks: MaskCache,
    budget: PageBudget,
    skipped: BTreeMap<String, usize>,
}

/// Counts an effect left out of a primitive that was otherwise drawn.
pub(crate) fn skip_effect(skipped: &mut BTreeMap<String, usize>, kind: &str) {
    *skipped.entry(kind.to_owned()).or_default() += 1;
}

struct Renderer<'k> {
    scale: f32,
    clips: ClipSurface,
    scratch: Scratch<'k>,
}

impl<'k> Renderer<'k> {
    fn new(
        width: u32,
        height: u32,
        glyphs: &'k mut GlyphCache,
        images: &'k mut ImageCache,
    ) -> Self {
        Self {
            scale: 1.0,
            clips: ClipSurface::default(),
            scratch: Scratch {
                glyphs,
                specs: FontSpecCache::default(),
                images: PageImages::new(images),
                masks: MaskCache::new(width, height),
                budget: PageBudget::new(width, height),
                skipped: BTreeMap::new(),
            },
        }
    }

    fn paint_page(
        &mut self,
        pixmap: &mut Pixmap,
        page: &'k DisplayPage,
        resources: &RenderResources<'_>,
    ) -> Result<(), String> {
        if let Some(background) = &page.background {
            let rect = Rect::from_xywh(0.0, 0.0, pixmap.width() as f32, pixmap.height() as f32)
                .ok_or_else(|| "invalid page background rectangle".to_string())?;
            let mut paint = Paint::default();
            paint.set_color(parse_color(background)?);
            pixmap.fill_rect(rect, &paint, Transform::identity(), None);
        }
        for border in page
            .page_borders
            .iter()
            .filter(|border| border.z_order == Some(PageBorderZOrder::Back))
        {
            paint_page_border(
                pixmap,
                border,
                &mut self.scratch.budget,
                Transform::from_scale(self.scale, self.scale),
            )?;
        }
        let (watermark, body) = page.primitives.split_at(
            page.watermark_primitive_count
                .unwrap_or(0)
                .min(page.primitives.len()),
        );
        for (index, primitive) in watermark.iter().enumerate() {
            self.scratch.images.at = PrimitiveAt {
                region: Region::Body,
                index,
            };
            self.paint_primitive(pixmap, primitive, resources, ImageScope::Body)?;
        }
        let header = (Region::Header, &page.header);
        for (place, region) in [header, (Region::Footer, &page.footer)] {
            let Some(region) = region else {
                continue;
            };
            let scope = ImageScope::HeaderFooter(&region.r_id);
            for (index, primitive) in region.primitives.iter().enumerate() {
                self.scratch.images.at = PrimitiveAt {
                    region: place,
                    index,
                };
                self.paint_primitive(pixmap, primitive, resources, scope)?;
            }
        }
        for (index, primitive) in body.iter().enumerate() {
            self.scratch.images.at = PrimitiveAt {
                region: Region::Body,
                index: watermark.len() + index,
            };
            self.paint_primitive(pixmap, primitive, resources, ImageScope::Body)?;
        }
        for (area_index, area) in page.note_areas.iter().enumerate() {
            let scope = ImageScope::Notes(NoteKind::from_region(area.kind.as_deref()));
            for (index, primitive) in area.separator_primitives.iter().enumerate() {
                self.scratch.images.at = PrimitiveAt {
                    region: Region::NoteSeparator(area_index),
                    index,
                };
                self.paint_primitive(pixmap, primitive, resources, scope)?;
            }
            for (index, primitive) in area.primitives.iter().enumerate() {
                self.scratch.images.at = PrimitiveAt {
                    region: Region::Note(area_index),
                    index,
                };
                self.paint_primitive(pixmap, primitive, resources, scope)?;
            }
        }
        for border in page
            .page_borders
            .iter()
            .filter(|border| border.z_order != Some(PageBorderZOrder::Back))
        {
            paint_page_border(
                pixmap,
                border,
                &mut self.scratch.budget,
                Transform::from_scale(self.scale, self.scale),
            )?;
        }
        Ok(())
    }

    fn paint_primitive(
        &mut self,
        pixmap: &mut Pixmap,
        primitive: &'k Primitive,
        resources: &RenderResources<'_>,
        scope: ImageScope<'k>,
    ) -> Result<(), String> {
        let attrs = primitive_attrs(primitive);
        validate_visual_attrs(primitive, attrs)?;
        let opacity = primitive_opacity(primitive)?;
        let clip = clip_rect(attrs)?.map(|clip| FRect {
            x: clip.x * self.scale,
            y: clip.y * self.scale,
            w: clip.w * self.scale,
            h: clip.h * self.scale,
        });
        let base = Transform::from_scale(self.scale, self.scale);
        let clips = &mut self.clips;
        let scratch = &mut self.scratch;
        if let Some(clip) = clip {
            clips.paint(pixmap, clip, scratch, |target, scratch, transform, mask| {
                paint_primitive_core(
                    target,
                    primitive,
                    resources,
                    scratch,
                    if base.is_identity() {
                        transform
                    } else {
                        transform.pre_concat(base)
                    },
                    mask,
                    opacity,
                    scope,
                )
            })
        } else {
            paint_primitive_core(
                pixmap, primitive, resources, scratch, base, None, opacity, scope,
            )
        }
    }
}

#[allow(clippy::too_many_arguments)]
fn paint_primitive_core<'k>(
    pixmap: &mut Pixmap,
    primitive: &'k Primitive,
    resources: &RenderResources<'_>,
    scratch: &mut Scratch<'k>,
    transform: Transform,
    mask: Option<&Mask>,
    opacity: f32,
    scope: ImageScope<'k>,
) -> Result<(), String> {
    match primitive {
        Primitive::Text(run) => {
            let retained_mask_bytes = scratch.masks.bytes;
            let mut context = PaintContext {
                pixmap,
                resources,
                cache: &mut *scratch.glyphs,
                specs: &mut scratch.specs,
                budget: &mut scratch.budget,
                base_transform: transform,
                mask,
                retained_mask_bytes,
                opacity,
                skipped: &mut scratch.skipped,
            };
            font::paint_text(&mut context, run)
        }
        Primitive::GlyphRun(run) => {
            let retained_mask_bytes = scratch.masks.bytes;
            let mut context = PaintContext {
                pixmap,
                resources,
                cache: &mut *scratch.glyphs,
                specs: &mut scratch.specs,
                budget: &mut scratch.budget,
                base_transform: transform,
                mask,
                retained_mask_bytes,
                opacity,
                skipped: &mut scratch.skipped,
            };
            font::paint_glyph_run(&mut context, run)
        }
        Primitive::Rect(rect) => paint_rect(pixmap, rect, transform, mask, opacity),
        Primitive::Line(line) => {
            paint_line_primitive(pixmap, line, transform, mask, opacity, &mut scratch.budget)
        }
        Primitive::Image(image) => paint_image(
            pixmap, image, resources, scratch, transform, mask, opacity, scope,
        ),
        Primitive::Shape(shape) => paint_shape(
            pixmap, shape, resources, scratch, transform, mask, opacity, scope,
        ),
        Primitive::Decoration(decoration) => paint_decoration(
            pixmap,
            decoration,
            transform,
            mask,
            opacity,
            &mut scratch.budget,
        ),
    }
}

fn paint_rect(
    pixmap: &mut Pixmap,
    primitive: &RectPrimitive,
    transform: Transform,
    mask: Option<&Mask>,
    opacity: f32,
) -> Result<(), String> {
    let rect = primitive_rect(
        &primitive.x,
        &primitive.y,
        &primitive.w,
        &primitive.h,
        "rectangle",
    )?;
    let mut paint = Paint::default();
    paint.set_color(color_with_opacity(&primitive.fill, opacity)?);
    paint.anti_alias = true;
    pixmap.fill_rect(rect, &paint, transform, mask);
    Ok(())
}

fn paint_line_primitive(
    pixmap: &mut Pixmap,
    line: &LinePrimitive,
    transform: Transform,
    mask: Option<&Mask>,
    opacity: f32,
    budget: &mut PageBudget,
) -> Result<(), String> {
    let x1 = number_f32(&line.x1)?;
    let y1 = number_f32(&line.y1)?;
    let x2 = number_f32(&line.x2)?;
    let y2 = number_f32(&line.y2)?;
    let width = number_f32(&line.stroke_width)?.max(0.5);
    let dash = line.dash.as_deref().map(number_slice).transpose()?;
    paint_border_recipe(
        pixmap,
        Segment { x1, y1, x2, y2 },
        width,
        &line.color,
        line.border_style.unwrap_or(DisplayBorderStyle::Solid),
        line.secondary_color.as_deref(),
        dash.as_deref(),
        transform,
        mask,
        opacity,
        budget,
    )
}

fn paint_decoration(
    pixmap: &mut Pixmap,
    decoration: &DecorationPrimitive,
    transform: Transform,
    mask: Option<&Mask>,
    opacity: f32,
    budget: &mut PageBudget,
) -> Result<(), String> {
    let x = number_f32(&decoration.x)?;
    let y = number_f32(&decoration.y)?;
    let w = number_f32(&decoration.w)?;
    let h = number_f32(&decoration.h)?;
    if w < 0.0 || h < 0.0 {
        return Err("decoration dimensions must be non-negative".to_string());
    }
    if let Some(style) = decoration.attrs.style
        && style != DisplayBorderStyle::Solid
    {
        return paint_border_recipe(
            pixmap,
            Segment {
                x1: x,
                y1: y + h / 2.0,
                x2: x + w,
                y2: y + h / 2.0,
            },
            h.max(1.0),
            &decoration.color,
            style,
            None,
            None,
            transform,
            mask,
            opacity,
            budget,
        );
    }
    if decoration.dashed || decoration.dotted {
        let thickness = h.max(1.0);
        let unit = if decoration.dotted {
            thickness
        } else {
            (thickness * 2.0).round().max(2.0)
        };
        let gap = if decoration.dotted {
            (thickness * 2.0).round().max(2.0)
        } else {
            unit
        };
        return stroke_segment(
            pixmap,
            Segment {
                x1: x,
                y1: y + h / 2.0,
                x2: x + w,
                y2: y + h / 2.0,
            },
            thickness,
            &decoration.color,
            Some(&[unit, gap]),
            transform,
            mask,
            opacity,
            StrokeStyle::default(),
            budget,
        );
    }
    let rect =
        Rect::from_xywh(x, y, w, h).ok_or_else(|| "invalid decoration rectangle".to_string())?;
    let mut paint = Paint::default();
    paint.set_color(color_with_opacity(&decoration.color, opacity)?);
    paint.anti_alias = true;
    pixmap.fill_rect(rect, &paint, transform, mask);
    Ok(())
}

#[allow(clippy::too_many_arguments)]
fn paint_shape<'k>(
    pixmap: &mut Pixmap,
    shape: &'k ShapePrimitive,
    resources: &RenderResources<'_>,
    scratch: &mut Scratch<'k>,
    transform: Transform,
    mask: Option<&Mask>,
    opacity: f32,
    scope: ImageScope<'k>,
) -> Result<(), String> {
    if shape.geometry_path.is_empty() && has_picture_fill(shape) {
        return Ok(());
    }
    let picture = picture_fill_source(shape, resources, scratch, scope);
    let failed_picture = has_picture_fill(shape) && picture.is_none();
    let budget = &mut scratch.budget;
    let (shadow, undrawn) = shape_shadow(&shape.attrs.effects)?;
    for _ in 0..undrawn {
        skip_effect(&mut scratch.skipped, "shape.effects");
    }
    budget.charge_path(shape.geometry_path.len() as u64)?;
    let path = build_shape_path(&shape.geometry_path)?;
    let visual = shape_transform(shape)?;
    let transform = transform.pre_concat(visual);
    let fill = if picture.is_some() || failed_picture {
        None
    } else {
        shape_fill(shape, opacity)?
    };
    let picture_draws = picture
        .as_ref()
        .map(|(source, intrinsic)| picture_fill_draws(shape, source, *intrinsic))
        .transpose()?;
    if let Some(draws) = &picture_draws {
        budget.charge_path(draws.draws.len() as u64)?;
        budget.charge_masks(
            scratch
                .masks
                .bytes
                .saturating_add(mask_bytes(pixmap.width(), pixmap.height())),
        )?;
    }
    let stroked = shape_stroke(shape, opacity)?;
    let mut ends = Vec::new();
    if let Some(stroked) = &stroked
        && (stroked.head.is_some() || stroked.tail.is_some())
        && let Some([start, next, previous, end]) = path_endpoints(&shape.geometry_path)?
    {
        let width = stroked.stroke.width;
        ends.extend(
            stroked
                .head
                .as_ref()
                .and_then(|head| line_end_path(head, start, next, width)),
        );
        ends.extend(
            stroked
                .tail
                .as_ref()
                .and_then(|tail| line_end_path(tail, end, previous, width)),
        );
        budget.charge_path(ends.len() as u64)?;
    }
    type Draw<'d> = Box<
        dyn Fn(&mut Pixmap, Transform, Option<&Mask>, &mut PageBudget) -> Result<(), String> + 'd,
    >;
    let mut parts: Vec<Draw<'_>> = Vec::new();
    if let (Some((source, _)), Some(draws)) = (&picture, &picture_draws) {
        let path = &path;
        parts.push(Box::new(
            move |target: &mut Pixmap, transform: Transform, mask: Option<&Mask>, _| {
                paint_picture_fill(target, path, source, draws, opacity, transform, mask);
                Ok(())
            },
        ));
    }
    if failed_picture {
        let path = &path;
        parts.push(Box::new(
            move |target: &mut Pixmap, transform: Transform, mask: Option<&Mask>, _| {
                paint_picture_placeholder(
                    target,
                    path,
                    Some(PlaceholderBorder::Stroke(path)),
                    transform,
                    mask,
                    opacity,
                );
                Ok(())
            },
        ));
    }
    if let Some(paint) = &fill {
        parts.push(Box::new(
            |target: &mut Pixmap, transform: Transform, mask: Option<&Mask>, _| {
                target.fill_path(&path, paint, FillRule::Winding, transform, mask);
                Ok(())
            },
        ));
    }
    if let Some(stroked) = &stroked {
        parts.push(Box::new(
            |target: &mut Pixmap, transform: Transform, mask: Option<&Mask>, budget| {
                if let Some(dash) = &stroked.dash {
                    let period = dash.iter().sum::<f32>();
                    if let Some(fragments) = clip_dashed_polyline(
                        &path,
                        &stroked.stroke,
                        transform,
                        (target.width(), target.height()),
                        f64::from(period),
                    ) {
                        budget.charge_scratch(
                            (std::mem::size_of_val(dash.as_slice()) as u64)
                                .saturating_mul(fragments.len() as u64),
                        )?;
                        for (fragment, phase) in &fragments {
                            budget.charge_clipped_dash(
                                stroke_path_length(fragment),
                                dash,
                                *phase % period,
                            )?;
                        }
                        if let Some(outline) =
                            clipped_dash_outline(fragments, dash, &stroked.stroke, transform)
                        {
                            target.fill_path(
                                &outline,
                                &stroked.paint,
                                FillRule::Winding,
                                transform,
                                mask,
                            );
                        }
                        return Ok(());
                    }
                    budget.charge_path(dash_segments(stroke_path_length(&path), dash))?;
                }
                target.stroke_path(&path, &stroked.paint, &stroked.stroke, transform, mask);
                Ok(())
            },
        ));
    }
    if let Some(stroked) = &stroked
        && !ends.is_empty()
    {
        let ends = &ends;
        let outline = Stroke {
            dash: None,
            ..stroked.stroke.clone()
        };
        parts.push(Box::new(
            move |target: &mut Pixmap, transform: Transform, mask: Option<&Mask>, _| {
                for (end, open) in ends {
                    if *open {
                        target.stroke_path(end, &stroked.paint, &outline, transform, mask);
                    } else {
                        target.fill_path(end, &stroked.paint, FillRule::Winding, transform, mask);
                    }
                }
                Ok(())
            },
        ));
    }
    let reach =
        stroked.as_ref().map_or(0.0, |stroked| stroked.stroke.width) * max_axis_scale(transform);
    let bounds = path.bounds().transform(transform).and_then(|bounds| {
        Rect::from_ltrb(
            bounds.left() - reach,
            bounds.top() - reach,
            bounds.right() + reach,
            bounds.bottom() + reach,
        )
    });
    for draw in &parts {
        if let (Some(shadow), Some(bounds)) = (shadow, bounds)
            && let Some(mut surface) = shadow::shadow_surface(
                (pixmap.width(), pixmap.height()),
                bounds,
                &shadow,
                budget,
                scratch.masks.bytes,
            )?
        {
            draw(
                &mut surface.pixmap,
                surface.offset.pre_concat(transform),
                None,
                budget,
            )?;
            shadow::composite_shadow(pixmap, mask, surface, &shadow);
        }
        draw(pixmap, transform, mask, budget)?;
    }
    Ok(())
}

/// The most tiles a picture fill repeats before it stretches instead, as the
/// web backend does.
const MAX_PICTURE_FILL_TILES: f32 = 4096.0;

fn has_picture_fill(shape: &ShapePrimitive) -> bool {
    shape
        .attrs
        .fill_paint
        .as_ref()
        .and_then(|paint| paint.get("kind"))
        .and_then(Value::as_str)
        == Some("picture")
}

/// A picture fill's decoded raster and, for an SVG, the size it tiles at.
type PictureSource = (Arc<DecodedPicture>, Option<(f32, f32)>);

fn picture_fill_source<'k>(
    shape: &'k ShapePrimitive,
    resources: &RenderResources<'_>,
    scratch: &mut Scratch<'k>,
    scope: ImageScope<'k>,
) -> Option<PictureSource> {
    if !has_picture_fill(shape) {
        return None;
    }
    let paint = shape.attrs.fill_paint.as_ref()?;
    let reference = paint
        .get("pictureSrc")
        .or_else(|| paint.get("pictureRelId"))
        .and_then(Value::as_str);
    let Some(source) = reference.and_then(|rel_id| image_source(rel_id, scope, resources)) else {
        scratch.images.skip(
            reference.unwrap_or_default(),
            PictureFailure::new(PictureReason::Missing),
        );
        return None;
    };
    let picture = scratch
        .images
        .resolve(reference.unwrap_or_default(), source)?;
    let intrinsic = picture.intrinsic;
    Some((picture, intrinsic))
}

/// What a picture fill draws: each source placement, the rectangle a stretched
/// picture stays inside, and its opacity.
struct PictureFillDraws {
    draws: Vec<Transform>,
    frame: Option<FRect>,
    opacity: f32,
}

fn fill_number(paint: &Value, object: &str, key: &str) -> f32 {
    paint
        .get(object)
        .and_then(|value| value.get(key))
        .and_then(Value::as_f64)
        .filter(|value| value.is_finite())
        .unwrap_or(0.0) as f32
}

fn picture_fill_draws(
    shape: &ShapePrimitive,
    source: &Pixmap,
    intrinsic: Option<(f32, f32)>,
) -> Result<PictureFillDraws, String> {
    let paint = shape
        .attrs
        .fill_paint
        .as_ref()
        .ok_or_else(|| "picture fill without a paint".to_string())?;
    let box_x = number_f32(&shape.x)?;
    let box_y = number_f32(&shape.y)?;
    let box_w = number_f32(&shape.w)?;
    let box_h = number_f32(&shape.h)?;
    let picture_opacity = paint
        .get("pictureOpacity")
        .and_then(Value::as_f64)
        .filter(|value| value.is_finite())
        .map_or(1.0, |value| value.clamp(0.0, 1.0) as f32);
    let tiled = paint.get("pictureFillMode").and_then(Value::as_str) == Some("tile");
    if tiled
        && let Some(draws) = picture_tiles(paint, source, intrinsic, box_x, box_y, box_w, box_h)
    {
        return Ok(PictureFillDraws {
            draws,
            frame: None,
            opacity: picture_opacity,
        });
    }
    let stretch = |key: &str| fill_number(paint, "pictureStretchRect", key).clamp(-10.0, 10.0);
    let (left, top) = (stretch("left"), stretch("top"));
    let (right, bottom) = (stretch("right"), stretch("bottom"));
    let frame = FRect {
        x: box_x + left * box_w,
        y: box_y + top * box_h,
        w: box_w * (1.0 - left - right),
        h: box_h * (1.0 - top - bottom),
    };
    let crop = |key: &str| fill_number(paint, "pictureSrcRect", key);
    let (source_width, source_height) = (source.width() as f32, source.height() as f32);
    let requested_w = source_width * (1.0 - crop("left") - crop("right"));
    let requested_h = source_height * (1.0 - crop("top") - crop("bottom"));
    if frame.w <= 0.0 || frame.h <= 0.0 || requested_w <= 0.0 || requested_h <= 0.0 {
        return Ok(PictureFillDraws {
            draws: Vec::new(),
            frame: None,
            opacity: picture_opacity,
        });
    }
    let (scale_x, scale_y) = (frame.w / requested_w, frame.h / requested_h);
    Ok(PictureFillDraws {
        draws: vec![Transform::from_row(
            scale_x,
            0.0,
            0.0,
            scale_y,
            frame.x - crop("left") * source_width * scale_x,
            frame.y - crop("top") * source_height * scale_y,
        )],
        frame: Some(frame),
        opacity: picture_opacity,
    })
}

/// The tile grid `a:tile` lays over a shape box, or `None` when it is empty or
/// past the cap, which stretches instead.
fn picture_tiles(
    paint: &Value,
    source: &Pixmap,
    intrinsic: Option<(f32, f32)>,
    box_x: f32,
    box_y: f32,
    box_w: f32,
    box_h: f32,
) -> Option<Vec<Transform>> {
    let (source_width, source_height) =
        intrinsic.unwrap_or((source.width() as f32, source.height() as f32));
    if box_w <= 0.0 || box_h <= 0.0 {
        return None;
    }
    let tile = |key: &str, default: f32| {
        paint
            .get("pictureTile")
            .and_then(|value| value.get(key))
            .and_then(Value::as_f64)
            .filter(|value| value.is_finite())
            .map_or(default, |value| value as f32)
    };
    let tile_w = (source_width * tile("scaleX", 1.0).clamp(0.01, 100.0)).max(1.0);
    let tile_h = (source_height * tile("scaleY", 1.0).clamp(0.01, 100.0)).max(1.0);
    if ((box_w / tile_w).ceil() + 1.0) * ((box_h / tile_h).ceil() + 1.0) > MAX_PICTURE_FILL_TILES {
        return None;
    }
    let text = |key: &str| {
        paint
            .get("pictureTile")
            .and_then(|value| value.get(key))
            .and_then(Value::as_str)
    };
    let alignment = text("alignment").unwrap_or("tl");
    let mut anchor_x = match alignment {
        "t" | "ctr" | "b" => box_x + (box_w - tile_w) / 2.0,
        "tr" | "r" | "br" => box_x + box_w - tile_w,
        _ => box_x,
    };
    let mut anchor_y = match alignment {
        "l" | "ctr" | "r" => box_y + (box_h - tile_h) / 2.0,
        "bl" | "b" | "br" => box_y + box_h - tile_h,
        _ => box_y,
    };
    anchor_x += tile("offsetX", 0.0).clamp(-100_000.0, 100_000.0);
    anchor_y += tile("offsetY", 0.0).clamp(-100_000.0, 100_000.0);
    let start_col = -((anchor_x - box_x) / tile_w).ceil() as i64;
    let start_row = -((anchor_y - box_y) / tile_h).ceil() as i64;
    let flip = text("flip").unwrap_or("none");
    let flip_x = matches!(flip, "x" | "xy");
    let flip_y = matches!(flip, "y" | "xy");
    let (scale_x, scale_y) = (
        tile_w / source.width() as f32,
        tile_h / source.height() as f32,
    );
    let mut draws = Vec::new();
    let mut row = start_row;
    loop {
        let y = anchor_y + row as f32 * tile_h;
        if y >= box_y + box_h {
            break;
        }
        let mut col = start_col;
        loop {
            let x = anchor_x + col as f32 * tile_w;
            if x >= box_x + box_w {
                break;
            }
            let mirror_x = flip_x && col.rem_euclid(2) == 1;
            let mirror_y = flip_y && row.rem_euclid(2) == 1;
            draws.push(Transform::from_row(
                if mirror_x { -scale_x } else { scale_x },
                0.0,
                0.0,
                if mirror_y { -scale_y } else { scale_y },
                if mirror_x { x + tile_w } else { x },
                if mirror_y { y + tile_h } else { y },
            ));
            col += 1;
        }
        row += 1;
    }
    Some(draws)
}

/// Draws a picture fill clipped to its shape, and to the outer mask if any.
fn paint_picture_fill(
    target: &mut Pixmap,
    path: &Path,
    source: &Pixmap,
    fill: &PictureFillDraws,
    opacity: f32,
    transform: Transform,
    outer: Option<&Mask>,
) {
    let Some(mut clip) = Mask::new(target.width(), target.height()) else {
        return;
    };
    clip.fill_path(path, FillRule::Winding, true, transform);
    if let Some(frame) = fill.frame
        && let Some(rect) = Rect::from_xywh(frame.x, frame.y, frame.w, frame.h)
    {
        clip.intersect_path(
            &PathBuilder::from_rect(rect),
            FillRule::Winding,
            true,
            transform,
        );
    }
    if let Some(outer) = outer {
        for (value, limit) in clip.data_mut().iter_mut().zip(outer.data()) {
            *value = ((u16::from(*value) * u16::from(*limit)) / 255) as u8;
        }
    }
    let paint = PixmapPaint {
        opacity: opacity * fill.opacity,
        quality: FilterQuality::Bicubic,
        ..PixmapPaint::default()
    };
    for placement in &fill.draws {
        target.draw_pixmap(
            0,
            0,
            source.as_ref(),
            &paint,
            transform.pre_concat(*placement),
            Some(&clip),
        );
    }
}

/// The largest factor `transform` stretches a length by along either axis.
fn max_axis_scale(transform: Transform) -> f32 {
    let x = (transform.sx * transform.sx + transform.ky * transform.ky).sqrt();
    let y = (transform.kx * transform.kx + transform.sy * transform.sy).sqrt();
    x.max(y)
}

/// The shadow the web backend draws for a shape, the first shadow, outer shadow
/// or glow, and how many of the shape's effects it leaves undrawn.
fn shape_shadow(effects: &[Value]) -> Result<(Option<shadow::Shadow>, usize), String> {
    let drawn = effects.iter().position(|effect| {
        matches!(
            effect.get("kind").and_then(Value::as_str),
            Some("shadow" | "outerShadow" | "glow")
        )
    });
    let Some(index) = drawn else {
        return Ok((None, effects.len()));
    };
    let effect = &effects[index];
    let number = |key: &str| {
        effect
            .get(key)
            .and_then(Value::as_f64)
            .filter(|value| value.is_finite())
    };
    let color = color_with_opacity(
        effect
            .get("color")
            .and_then(Value::as_str)
            .unwrap_or("#000000"),
        1.0,
    )?;
    let blur = number("blurRadius")
        .or_else(|| number("size"))
        .unwrap_or(0.0)
        .max(0.0) as f32;
    let (dx, dy) = if effect.get("kind").and_then(Value::as_str) == Some("glow") {
        (0.0, 0.0)
    } else {
        let radians = number("direction").unwrap_or(0.0).to_radians();
        let distance = number("distance").unwrap_or(0.0);
        (
            (radians.cos() * distance) as f32,
            (radians.sin() * distance) as f32,
        )
    };
    Ok((
        Some(shadow::Shadow::new(color, blur, dx, dy)),
        effects.len() - 1,
    ))
}

fn shape_fill(shape: &ShapePrimitive, opacity: f32) -> Result<Option<Paint<'static>>, String> {
    let Some(value) = &shape.attrs.fill_paint else {
        return shape
            .fill
            .as_deref()
            .map(|color| solid_paint(color, opacity))
            .transpose();
    };
    let object = value
        .as_object()
        .ok_or_else(|| "shape fillPaint must be an object".to_string())?;
    ensure_keys(
        object,
        &[
            "kind",
            "color",
            "angle",
            "stops",
            "gradientType",
            "patternPreset",
            "foregroundColor",
            "backgroundColor",
            "pictureRelId",
            "pictureFillMode",
            "pictureSrc",
            "pictureSrcRect",
            "pictureTile",
            "pictureStretchRect",
            "pictureOpacity",
            "themeRefIndex",
        ],
        "shape fillPaint",
    )?;
    let kind = object
        .get("kind")
        .and_then(Value::as_str)
        .unwrap_or("solid");
    match kind {
        "none" => {
            reject_shape_fill_fields(
                object,
                &[
                    "color",
                    "angle",
                    "stops",
                    "gradientType",
                    "patternPreset",
                    "foregroundColor",
                    "backgroundColor",
                    "pictureRelId",
                    "pictureFillMode",
                    "pictureSrc",
                    "pictureSrcRect",
                    "pictureTile",
                    "pictureStretchRect",
                    "pictureOpacity",
                ],
            )?;
            Ok(None)
        }
        "solid" | "theme" => {
            reject_shape_fill_fields(
                object,
                &[
                    "angle",
                    "stops",
                    "gradientType",
                    "patternPreset",
                    "foregroundColor",
                    "backgroundColor",
                    "pictureRelId",
                    "pictureFillMode",
                    "pictureSrc",
                    "pictureSrcRect",
                    "pictureTile",
                    "pictureStretchRect",
                    "pictureOpacity",
                ],
            )?;
            let Some(color) = object
                .get("color")
                .and_then(Value::as_str)
                .or(shape.fill.as_deref())
            else {
                return Ok(None);
            };
            Ok(Some(solid_paint(color, opacity)?))
        }
        "gradient" => gradient_paint(shape, object, opacity).map(Some),
        "pattern" => Err("unsupported shape fillPaint kind: pattern".to_string()),
        "picture" => shape
            .fill
            .as_deref()
            .map(|color| solid_paint(color, opacity))
            .transpose(),
        other => Err(format!("unsupported shape fillPaint kind: {other}")),
    }
}

fn reject_shape_fill_fields(
    object: &serde_json::Map<String, Value>,
    fields: &[&str],
) -> Result<(), String> {
    if let Some(field) = fields.iter().find(|field| object.contains_key(**field)) {
        return Err(format!(
            "unsupported shape {field} field for this fill kind"
        ));
    }
    Ok(())
}

fn gradient_paint(
    shape: &ShapePrimitive,
    object: &serde_json::Map<String, Value>,
    opacity: f32,
) -> Result<Paint<'static>, String> {
    for field in [
        "patternPreset",
        "foregroundColor",
        "backgroundColor",
        "pictureRelId",
        "pictureFillMode",
        "pictureSrc",
        "pictureSrcRect",
        "pictureTile",
        "pictureStretchRect",
        "pictureOpacity",
    ] {
        if object.contains_key(field) {
            return Err(format!("unsupported gradient fill field: {field}"));
        }
    }
    let fallback = object
        .get("color")
        .and_then(Value::as_str)
        .or(shape.fill.as_deref())
        .unwrap_or("#000000");
    let stops = gradient_stops(object.get("stops"), fallback, opacity)?;
    let x = number_f32(&shape.x)?;
    let y = number_f32(&shape.y)?;
    let w = number_f32(&shape.w)?;
    let h = number_f32(&shape.h)?;
    let gradient_type = object
        .get("gradientType")
        .and_then(Value::as_str)
        .unwrap_or("linear");
    let shader = match gradient_type {
        "linear" => {
            let angle = object
                .get("angle")
                .map(value_f32)
                .transpose()?
                .unwrap_or(0.0);
            let radians = angle.to_radians();
            let dx = radians.cos();
            let dy = radians.sin();
            let cx = x + w / 2.0;
            let cy = y + h / 2.0;
            let reach = dx.abs() * w / 2.0 + dy.abs() * h / 2.0;
            LinearGradient::new(
                Point::from_xy(cx - dx * reach, cy - dy * reach),
                Point::from_xy(cx + dx * reach, cy + dy * reach),
                stops,
                SpreadMode::Pad,
                Transform::identity(),
            )
        }
        "radial" | "rectangular" | "path" => {
            let center = Point::from_xy(x + w / 2.0, y + h / 2.0);
            RadialGradient::new(
                center,
                0.0,
                center,
                w.max(h) / 2.0,
                stops,
                SpreadMode::Pad,
                Transform::identity(),
            )
        }
        other => return Err(format!("unsupported gradient type: {other}")),
    }
    .ok_or_else(|| "invalid shape gradient".to_string())?;
    Ok(Paint {
        shader,
        anti_alias: true,
        ..Paint::default()
    })
}

fn gradient_stops(
    value: Option<&Value>,
    fallback: &str,
    opacity: f32,
) -> Result<Vec<GradientStop>, String> {
    let mut stops = Vec::new();
    if let Some(value) = value {
        let values = value
            .as_array()
            .ok_or_else(|| "gradient stops must be an array".to_string())?;
        for value in values {
            let object = value
                .as_object()
                .ok_or_else(|| "gradient stop must be an object".to_string())?;
            ensure_keys(object, &["position", "color"], "gradient stop")?;
            let mut position = object
                .get("position")
                .map(value_f32)
                .transpose()?
                .unwrap_or(0.0);
            if position > 1.0 {
                position /= 100_000.0;
            }
            let color = object
                .get("color")
                .and_then(Value::as_str)
                .unwrap_or(fallback);
            stops.push((
                position.clamp(0.0, 1.0),
                color_with_opacity(color, opacity)?,
            ));
        }
    }
    if stops.is_empty() {
        let color = color_with_opacity(fallback, opacity)?;
        stops.push((0.0, color));
        stops.push((1.0, color));
    } else if stops.len() == 1 {
        let color = stops[0].1;
        stops.clear();
        stops.push((0.0, color));
        stops.push((1.0, color));
    }
    stops.sort_by(|left, right| left.0.total_cmp(&right.0));
    Ok(stops
        .into_iter()
        .map(|(position, color)| GradientStop::new(position, color))
        .collect())
}

/// A resolved shape stroke, keeping the dash array the [`Stroke`] hides so the
/// path it expands into can be charged.
struct ShapeStroke {
    paint: Paint<'static>,
    stroke: Stroke,
    dash: Option<Vec<f32>>,
    head: Option<LineEnd>,
    tail: Option<LineEnd>,
}

/// An arrowhead, oval or diamond at one end of an open shape outline.
#[derive(Clone)]
struct LineEnd {
    kind: String,
    width: f32,
    length: f32,
}

fn line_end(value: Option<&Value>) -> Result<Option<LineEnd>, String> {
    let Some(object) = value.filter(|value| !value.is_null()) else {
        return Ok(None);
    };
    let object = object
        .as_object()
        .ok_or_else(|| "shape stroke line end must be an object".to_string())?;
    ensure_keys(
        object,
        &["type", "width", "length"],
        "shape stroke line end",
    )?;
    let kind = object.get("type").and_then(Value::as_str).unwrap_or("none");
    if kind == "none" {
        return Ok(None);
    }
    let scale = |key: &str, base: f32| match object.get(key).and_then(Value::as_str) {
        Some("sm") => base * 0.75,
        Some("lg") => base * 1.5,
        _ => base,
    };
    Ok(Some(LineEnd {
        kind: kind.to_owned(),
        width: scale("width", 2.0),
        length: scale("length", 4.0),
    }))
}

fn path_endpoints(commands: &[ShapePathCommand]) -> Result<Option<[(f32, f32); 4]>, String> {
    let mut points = Vec::new();
    for command in commands {
        let (x, y) = match command {
            ShapePathCommand::Move { x, y } | ShapePathCommand::Line { x, y } => (x, y),
            ShapePathCommand::Quad { cpx, cpy, x, y } => {
                points.push((number_f32(cpx)?, number_f32(cpy)?));
                (x, y)
            }
            ShapePathCommand::Cubic {
                cp1x,
                cp1y,
                cp2x,
                cp2y,
                x,
                y,
            } => {
                points.push((number_f32(cp1x)?, number_f32(cp1y)?));
                points.push((number_f32(cp2x)?, number_f32(cp2y)?));
                (x, y)
            }
            ShapePathCommand::Close => continue,
        };
        points.push((number_f32(x)?, number_f32(y)?));
    }
    points.dedup();
    let count = points.len();
    if count < 2 {
        return Ok(None);
    }
    Ok(Some([
        points[0],
        points[1],
        points[count - 2],
        points[count - 1],
    ]))
}

/// The path a line end fills, and whether an open `arrow` strokes it instead.
fn line_end_path(
    end: &LineEnd,
    tip: (f32, f32),
    toward: (f32, f32),
    stroke_width: f32,
) -> Option<(Path, bool)> {
    let angle = (toward.1 - tip.1).atan2(toward.0 - tip.0);
    let (sin, cos) = angle.sin_cos();
    let length = stroke_width * end.length;
    let half_width = stroke_width * end.width;
    let base = (tip.0 + cos * length, tip.1 + sin * length);
    let normal = (-sin * half_width, cos * half_width);
    if end.kind == "oval" {
        return PathBuilder::from_circle(tip.0, tip.1, half_width).map(|path| (path, false));
    }
    let mut builder = PathBuilder::new();
    builder.move_to(tip.0, tip.1);
    builder.line_to(base.0 + normal.0, base.1 + normal.1);
    if end.kind == "diamond" {
        builder.line_to(tip.0 + cos * length * 2.0, tip.1 + sin * length * 2.0);
    }
    builder.line_to(base.0 - normal.0, base.1 - normal.1);
    builder.close();
    builder.finish().map(|path| (path, end.kind == "arrow"))
}

fn shape_stroke(shape: &ShapePrimitive, opacity: f32) -> Result<Option<ShapeStroke>, String> {
    let mut color = shape.stroke.as_ref().map(|stroke| stroke.color.as_str());
    let mut width = shape
        .stroke
        .as_ref()
        .map(|stroke| number_f32(&stroke.width))
        .transpose()?
        .unwrap_or(1.0);
    let mut dash_name = shape
        .stroke
        .as_ref()
        .and_then(|stroke| stroke.dash.as_deref());
    let mut custom_dash = None;
    let mut style = StrokeStyle::default();
    let (mut head, mut tail) = (None, None);
    if let Some(value) = &shape.attrs.stroke_paint {
        let object = value
            .as_object()
            .ok_or_else(|| "shape strokePaint must be an object".to_string())?;
        ensure_keys(
            object,
            &[
                "color",
                "width",
                "dash",
                "customDash",
                "compound",
                "alignment",
                "cap",
                "join",
                "miterLimit",
                "headEnd",
                "tailEnd",
            ],
            "shape strokePaint",
        )?;
        color = object.get("color").and_then(Value::as_str).or(color);
        if let Some(value) = object.get("width") {
            width = value_f32(value)?;
        }
        dash_name = object.get("dash").and_then(Value::as_str).or(dash_name);
        custom_dash = object
            .get("customDash")
            .map(value_number_array)
            .transpose()?;
        if let Some(compound) = object.get("compound").and_then(Value::as_str)
            && compound != "single"
        {
            return Err(format!("unsupported shape stroke compound: {compound}"));
        }
        if let Some(alignment) = object.get("alignment").and_then(Value::as_str)
            && alignment != "center"
        {
            return Err(format!("unsupported shape stroke alignment: {alignment}"));
        }
        head = line_end(object.get("headEnd"))?;
        tail = line_end(object.get("tailEnd"))?;
        if let Some(cap) = object.get("cap").and_then(Value::as_str) {
            style.cap = match cap {
                "flat" => LineCap::Butt,
                "round" => LineCap::Round,
                "square" => LineCap::Square,
                other => return Err(format!("unsupported shape stroke cap: {other}")),
            };
        }
        if let Some(join) = object.get("join").and_then(Value::as_str) {
            style.join = match join {
                "miter" => LineJoin::Miter,
                "round" => LineJoin::Round,
                "bevel" => LineJoin::Bevel,
                other => return Err(format!("unsupported shape stroke join: {other}")),
            };
        }
        if let Some(limit) = object.get("miterLimit") {
            style.miter_limit = value_f32(limit)?.max(1.0);
        }
    }
    if shape.stroke.is_none() && shape.attrs.stroke_paint.is_none() {
        return Ok(None);
    }
    if width < 0.0 {
        return Err("shape stroke width must be non-negative".to_string());
    }
    if width == 0.0 {
        return Ok(None);
    }
    let color = color.unwrap_or("#000000");
    let dash = if let Some(values) = custom_dash {
        Some(
            values
                .into_iter()
                .map(|value| value.max(0.0) * width)
                .collect(),
        )
    } else {
        shape_dash_pattern(dash_name, width)?
    };
    let mut paint = Paint::default();
    paint.set_color(color_with_opacity(color, opacity)?);
    paint.anti_alias = true;
    let stroke = stroke_style(width, dash.as_deref(), style)?;
    Ok(Some(ShapeStroke {
        paint,
        stroke,
        dash,
        head,
        tail,
    }))
}

fn shape_transform(shape: &ShapePrimitive) -> Result<Transform, String> {
    let Some(value) = &shape.transform else {
        return Ok(Transform::identity());
    };
    let x = number_f32(&shape.x)?;
    let y = number_f32(&shape.y)?;
    let w = number_f32(&shape.w)?;
    let h = number_f32(&shape.h)?;
    let center_x = x + w / 2.0;
    let center_y = y + h / 2.0;
    let mut transform = Transform::identity();
    if let Some(rotation) = &value.rotation {
        transform = transform.pre_concat(Transform::from_rotate_at(
            number_f32(rotation)?,
            center_x,
            center_y,
        ));
    }
    if value.flip_h || value.flip_v {
        transform = transform.pre_concat(scale_at(
            if value.flip_h { -1.0 } else { 1.0 },
            if value.flip_v { -1.0 } else { 1.0 },
            center_x,
            center_y,
        ));
    }
    Ok(transform)
}

fn build_shape_path(commands: &[ShapePathCommand]) -> Result<Path, String> {
    let mut builder = PathBuilder::new();
    for command in commands {
        match command {
            ShapePathCommand::Move { x, y } => {
                builder.move_to(number_f32(x)?, number_f32(y)?);
            }
            ShapePathCommand::Line { x, y } => {
                builder.line_to(number_f32(x)?, number_f32(y)?);
            }
            ShapePathCommand::Quad { cpx, cpy, x, y } => {
                builder.quad_to(
                    number_f32(cpx)?,
                    number_f32(cpy)?,
                    number_f32(x)?,
                    number_f32(y)?,
                );
            }
            ShapePathCommand::Cubic {
                cp1x,
                cp1y,
                cp2x,
                cp2y,
                x,
                y,
            } => {
                builder.cubic_to(
                    number_f32(cp1x)?,
                    number_f32(cp1y)?,
                    number_f32(cp2x)?,
                    number_f32(cp2y)?,
                    number_f32(x)?,
                    number_f32(y)?,
                );
            }
            ShapePathCommand::Close => builder.close(),
        }
    }
    builder
        .finish()
        .ok_or_else(|| "shape path has no drawable commands".to_string())
}

const PLACEHOLDER_FILL: [u8; 4] = [242, 242, 242, 255];
const PLACEHOLDER_BORDER: [u8; 4] = [191, 191, 191, 255];

/// Where a placeholder's border goes: a ring filled exactly inside a frame, or
/// a 1-unit stroke along an outline.
enum PlaceholderBorder<'p> {
    Ring(&'p Path),
    Stroke(&'p Path),
}

/// What a picture this backend cannot draw paints: a light box with a border, no text.
fn paint_picture_placeholder(
    pixmap: &mut Pixmap,
    path: &Path,
    border: Option<PlaceholderBorder<'_>>,
    transform: Transform,
    mask: Option<&Mask>,
    opacity: f32,
) {
    let mut paint = Paint::default();
    let [r, g, b, a] = PLACEHOLDER_FILL;
    let mut fill = Color::from_rgba8(r, g, b, a);
    fill.apply_opacity(opacity.clamp(0.0, 1.0));
    paint.set_color(fill);
    paint.anti_alias = true;
    pixmap.fill_path(path, &paint, FillRule::Winding, transform, mask);
    let [r, g, b, a] = PLACEHOLDER_BORDER;
    let mut color = Color::from_rgba8(r, g, b, a);
    color.apply_opacity(opacity.clamp(0.0, 1.0));
    paint.set_color(color);
    if let Some(PlaceholderBorder::Ring(ring)) = border {
        pixmap.fill_path(ring, &paint, FillRule::EvenOdd, transform, mask);
    } else if let Some(PlaceholderBorder::Stroke(outline)) = border {
        let stroke = Stroke {
            width: 1.0,
            ..Stroke::default()
        };
        pixmap.stroke_path(outline, &paint, &stroke, transform, mask);
    } else {
        pixmap.fill_path(path, &paint, FillRule::Winding, transform, mask);
    }
}

/// What a picture is reported by: its source, or for one with none, its
/// relationship id.
fn picture_name(image: &ImagePrimitive) -> &str {
    if image.rel_id.is_empty() {
        image.relationship_id.as_deref().unwrap_or_default()
    } else {
        &image.rel_id
    }
}

#[allow(clippy::too_many_arguments)]
fn paint_image<'k>(
    pixmap: &mut Pixmap,
    image: &'k ImagePrimitive,
    resources: &RenderResources<'_>,
    scratch: &mut Scratch<'k>,
    transform: Transform,
    mask: Option<&Mask>,
    opacity: f32,
    scope: ImageScope<'k>,
) -> Result<(), String> {
    if image.filter.is_some() {
        skip_effect(&mut scratch.skipped, "image.filter");
    }
    if !image.attrs.effects.is_empty() {
        skip_effect(&mut scratch.skipped, "image.effects");
    }
    let decoded = match image_source(&image.rel_id, scope, resources) {
        Some(source) => scratch.images.resolve(&image.rel_id, source),
        None => {
            scratch.images.skip(
                picture_name(image),
                PictureFailure::new(PictureReason::Missing),
            );
            None
        }
    };
    let frame = image_frame(image)?;
    if frame.w == 0.0 || frame.h == 0.0 {
        return Ok(());
    }
    let visual = image_transform(image, frame)?;
    let image_transform = transform.pre_concat(visual);
    let Some(decoded) = decoded else {
        let rect = Rect::from_xywh(frame.x, frame.y, frame.w, frame.h)
            .ok_or_else(|| "invalid image placeholder rectangle".to_string())?;
        let ellipse = is_ellipse_image(image);
        let path = if ellipse {
            PathBuilder::from_oval(rect)
                .ok_or_else(|| "invalid image placeholder ellipse".to_string())?
        } else {
            PathBuilder::from_rect(rect)
        };
        let border = if ellipse {
            Rect::from_xywh(frame.x + 0.5, frame.y + 0.5, frame.w - 1.0, frame.h - 1.0)
                .and_then(PathBuilder::from_oval)
        } else {
            Rect::from_xywh(frame.x + 1.0, frame.y + 1.0, frame.w - 2.0, frame.h - 2.0).and_then(
                |inner| {
                    let mut ring = PathBuilder::new();
                    ring.push_rect(rect);
                    ring.push_rect(inner);
                    ring.finish()
                },
            )
        };
        let frame_mask = if ellipse {
            scratch.budget.charge_masks(
                scratch
                    .masks
                    .bytes
                    .saturating_add(mask_bytes(pixmap.width(), pixmap.height())),
            )?;
            Some(ellipse_mask(pixmap, frame, image_transform, mask)?)
        } else {
            None
        };
        paint_picture_placeholder(
            pixmap,
            &path,
            border.as_ref().map(|border| {
                if ellipse {
                    PlaceholderBorder::Stroke(border)
                } else {
                    PlaceholderBorder::Ring(border)
                }
            }),
            image_transform,
            frame_mask.as_ref().or(mask),
            opacity,
        );
        paint_image_border(
            pixmap,
            image,
            frame,
            image_transform,
            mask,
            opacity,
            &mut scratch.budget,
        )?;
        return paint_image_revision(
            pixmap,
            image,
            frame,
            image_transform,
            mask,
            opacity,
            &mut scratch.budget,
        );
    };
    let source: &Pixmap = &decoded;
    let source_quarter_turn = decoded.quarter_turn;
    let crop = image.crop.as_ref();
    let source_width = source.width() as f32;
    let source_height = source.height() as f32;
    let left = crop
        .map(|crop| number_f32(&crop.left))
        .transpose()?
        .unwrap_or(0.0);
    let top = crop
        .map(|crop| number_f32(&crop.top))
        .transpose()?
        .unwrap_or(0.0);
    let right = crop
        .map(|crop| number_f32(&crop.right))
        .transpose()?
        .unwrap_or(0.0);
    let bottom = crop
        .map(|crop| number_f32(&crop.bottom))
        .transpose()?
        .unwrap_or(0.0);
    let requested_x = left * source_width;
    let requested_y = top * source_height;
    let requested_w = source_width * (1.0 - left - right);
    let requested_h = source_height * (1.0 - top - bottom);
    if requested_w <= 0.0 || requested_h <= 0.0 {
        return Ok(());
    }
    let whole = [
        frame.x - requested_x * frame.w / requested_w,
        frame.y - requested_y * frame.h / requested_h,
        source_width * frame.w / requested_w,
        source_height * frame.h / requested_h,
    ];
    let upright = source_quarter_turn.and_then(|turn| turn.upright(whole, [0.0; 4]));
    let source_to_frame = match upright {
        Some(photo) => {
            let [x, y, w, h] = photo.rect;
            let [a, b, c, d, e, f] = photo.matrix;
            Transform::from_row(a, b, c, d, e, f).pre_concat(Transform::from_row(
                w / source_width,
                0.0,
                0.0,
                h / source_height,
                x,
                y,
            ))
        }
        None => Transform::from_row(
            frame.w / requested_w,
            0.0,
            0.0,
            frame.h / requested_h,
            whole[0],
            whole[1],
        ),
    };
    let mut frame_mask = if is_ellipse_image(image) {
        scratch.budget.charge_masks(
            scratch
                .masks
                .bytes
                .saturating_add(mask_bytes(pixmap.width(), pixmap.height())),
        )?;
        Some(Rc::new(ellipse_mask(pixmap, frame, image_transform, mask)?))
    } else {
        crop.is_some()
            .then(|| {
                crop_mask(
                    pixmap,
                    frame,
                    image_transform,
                    mask,
                    &mut scratch.masks,
                    &mut scratch.budget,
                )
            })
            .transpose()?
    };
    let paint = PixmapPaint {
        opacity,
        quality: FilterQuality::Bicubic,
        ..PixmapPaint::default()
    };
    pixmap.draw_pixmap(
        0,
        0,
        source.as_ref(),
        &paint,
        image_transform.pre_concat(source_to_frame),
        frame_mask.as_deref().or(mask),
    );
    frame_mask.take();
    paint_image_border(
        pixmap,
        image,
        frame,
        image_transform,
        mask,
        opacity,
        &mut scratch.budget,
    )?;
    paint_image_revision(
        pixmap,
        image,
        frame,
        image_transform,
        mask,
        opacity,
        &mut scratch.budget,
    )
}

/// Where a reference's bytes come from. A `data:` payload stays encoded so the
/// cache is consulted before base64 expands it.
enum ImageSource<'k, 'b> {
    Data(&'k str),
    Registered(&'b [u8]),
}

/// The bytes a reference resolves to, or `None` when it resolves to nothing.
fn image_source<'k, 'b>(
    rel_id: &'k str,
    scope: ImageScope<'_>,
    resources: &RenderResources<'b>,
) -> Option<ImageSource<'k, 'b>> {
    if rel_id.starts_with("data:") {
        let (metadata, payload) = rel_id.split_once(',')?;
        if !metadata.ends_with(";base64") {
            return None;
        }
        return Some(ImageSource::Data(payload));
    }
    let key = scoped_image_key(scope, rel_id);
    if let Some(bytes) = resources.images.get(&key) {
        return Some(ImageSource::Registered(bytes.as_slice()));
    }
    let bytes = legacy_body_image(rel_id, scope, resources)?;
    Some(ImageSource::Registered(bytes))
}

/// [`ImageMap`] shipped keyed by bare relationship id, so a body image still
/// resolves that way. The body alone: a header reaching a bare key is the
/// cross-part lookup scoping exists to prevent. A relationship id carrying the
/// separator would spell another part's scoped key, so it resolves to nothing.
fn legacy_body_image<'b>(
    rel_id: &str,
    scope: ImageScope<'_>,
    resources: &RenderResources<'b>,
) -> Option<&'b [u8]> {
    if !matches!(scope, ImageScope::Body) || rel_id.contains(SCOPE_SEPARATOR) {
        return None;
    }
    resources.images.get(rel_id).map(Vec::as_slice)
}

/// What resolving one source charged a page's image budget, in check order.
#[derive(Clone, Copy, Default)]
struct ImageCharge {
    bytes_pre: u64,
    pixels: u64,
    reduced: u64,
    bytes_post: u64,
    work: u64,
}

/// What a decode learned about a source.
enum Decode {
    Decoded(Pixmap),
    /// Kept smaller because this page has no room left for it as it is.
    Smaller(Pixmap),
    Refused(PictureReason),
    OverBudget,
}

/// Decoder limits holding one image to its declared size and its decoder to
/// `max_alloc` bytes, so a frame larger than the declared size fails against
/// the budget left instead of the default limit.
fn decoder_limits(declared_width: u32, declared_height: u32, max_alloc: u64) -> image::Limits {
    let mut limits = image::Limits::default();
    limits.max_image_width = Some(declared_width);
    limits.max_image_height = Some(declared_height);
    limits.max_alloc = Some(max_alloc);
    limits
}

/// A decoded image and what resolving it cost the page that decoded it.
struct CachedImage {
    outcome: Option<Arc<DecodedPicture>>,
    refusal: Option<PictureFailure>,
    charge: ImageCharge,
    weight: u64,
    stamp: u64,
}

/// Decoded page images shared across an export's renders, keyed by seeded
/// content digest and bounded by [`MAX_IMAGE_CACHE_BYTES`] with LRU eviction.
pub struct ImageCache {
    entries: HashMap<u64, CachedImage>,
    recency: BTreeMap<(u64, u64), ()>,
    clock: u64,
    bytes: u64,
    hasher: std::hash::RandomState,
    fontdb: Option<(u64, usize, Arc<svg::usvg::fontdb::Database>)>,
}

impl Default for ImageCache {
    fn default() -> Self {
        Self::new()
    }
}

impl ImageCache {
    pub fn new() -> Self {
        Self {
            entries: HashMap::new(),
            recency: BTreeMap::new(),
            clock: 0,
            bytes: 0,
            hasher: std::hash::RandomState::new(),
            fontdb: None,
        }
    }

    /// The faces a metafile's text renders with, rebuilt when the store grows.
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

    /// Content digest of one source's bytes, namespaced by source kind.
    fn key(&self, source: &ImageSource<'_, '_>) -> u64 {
        let mut hasher = self.hasher.build_hasher();
        match source {
            ImageSource::Data(payload) => {
                hasher.write_u8(0);
                hasher.write(payload.as_bytes());
            }
            ImageSource::Registered(bytes) => {
                hasher.write_u8(1);
                hasher.write(bytes);
            }
        }
        hasher.finish()
    }

    /// A cached outcome, renewed as the cache's most recently resolved.
    fn get(&mut self, key: u64) -> Option<(ImageOutcome, ImageCharge)> {
        let entry = self.entries.get_mut(&key)?;
        self.recency.remove(&(entry.stamp, key));
        self.clock += 1;
        entry.stamp = self.clock;
        self.recency.insert((self.clock, key), ());
        let outcome = match &entry.outcome {
            Some(pixmap) => Ok(Arc::clone(pixmap)),
            None => Err(entry.refusal?),
        };
        Some((outcome, entry.charge))
    }

    /// Caches one decode, evicting least-recently-resolved entries until under budget.
    fn insert(&mut self, key: u64, result: ImageOutcome, charge: ImageCharge) {
        let (outcome, refusal) = match result {
            Ok(pixmap) => (Some(pixmap), None),
            Err(refusal) => (None, Some(refusal)),
        };
        let weight = outcome
            .as_ref()
            .map_or(0, |pixmap| pixmap.data().len() as u64)
            + IMAGE_CACHE_ENTRY_BYTES;
        if let Some(old) = self.entries.get(&key) {
            self.recency.remove(&(old.stamp, key));
            self.bytes -= old.weight;
        }
        self.clock += 1;
        self.entries.insert(
            key,
            CachedImage {
                outcome,
                refusal,
                charge,
                weight,
                stamp: self.clock,
            },
        );
        self.recency.insert((self.clock, key), ());
        self.bytes += weight;
        while self.bytes > MAX_IMAGE_CACHE_BYTES {
            let Some(&(stamp, evicted)) = self.recency.keys().next() else {
                break;
            };
            self.recency.remove(&(stamp, evicted));
            if let Some(entry) = self.entries.remove(&evicted) {
                self.bytes -= entry.weight;
            }
        }
    }
}

/// One page's view over a shared [`ImageCache`]: the first reference to a
/// source pays this page's decode budget, later references resolve free.
struct PageImages<'c> {
    cache: &'c mut ImageCache,
    fonts: Option<&'c FontStore>,
    resolved: HashMap<u64, ImageOutcome>,
    pixels: u64,
    reduced: u64,
    bytes: u64,
    work: u64,
    replay: ooxml_metafile::ReplayBudget,
    intrinsic: Option<(f32, f32)>,
    skipped: usize,
    pictures: Vec<SkippedPicture>,
    refusal: Option<PictureFailure>,
    at: PrimitiveAt,
}

impl<'c> PageImages<'c> {
    fn new(cache: &'c mut ImageCache) -> Self {
        Self {
            cache,
            fonts: None,
            resolved: HashMap::new(),
            pixels: 0,
            reduced: 0,
            bytes: 0,
            work: 0,
            replay: ooxml_metafile::ReplayBudget::default(),
            intrinsic: None,
            skipped: 0,
            pictures: Vec::new(),
            refusal: None,
            at: PrimitiveAt {
                region: Region::Body,
                index: 0,
            },
        }
    }

    fn skip(&mut self, id: &str, failure: PictureFailure) {
        let id = if id.starts_with("data:") {
            id.split_once(',').map_or(id, |(prefix, _)| prefix)
        } else {
            id
        };
        self.pictures.push(SkippedPicture {
            id: id.to_owned(),
            reason: failure.reason,
            limit: failure.limit,
            actual: failure.actual,
            unit: failure.unit,
            at: self.at,
        });
        self.skipped += 1;
    }

    fn resolve(&mut self, id: &str, source: ImageSource<'_, '_>) -> Option<Arc<DecodedPicture>> {
        let key = self.cache.key(&source);
        let outcome = if let Some(outcome) = self.resolved.get(&key) {
            outcome.clone()
        } else {
            let outcome = match self.cache.get(key) {
                Some((Err(failure), charge)) => {
                    if !self.charge(charge) {
                        self.refusal = None;
                    }
                    Err(failure)
                }
                Some((cached, charge)) if self.charge(charge) => cached,
                Some((cached, _)) => {
                    let quarter_turn = cached.ok().and_then(|picture| picture.quarter_turn);
                    let smaller = self.smaller_source(source);
                    let intrinsic = self.intrinsic.take();
                    let failure = self.refusal.take();
                    smaller
                        .map(|pixmap| {
                            Arc::new(DecodedPicture {
                                pixmap,
                                intrinsic,
                                quarter_turn,
                            })
                        })
                        .ok_or_else(|| {
                            failure.unwrap_or_else(|| PictureFailure::new(PictureReason::Budget))
                        })
                }
                None => self.materialize(key, source),
            };
            self.resolved.insert(key, outcome.clone());
            outcome
        };
        match outcome {
            Ok(pixmap) => Some(pixmap),
            Err(failure) => {
                self.skip(id, failure);
                None
            }
        }
    }

    fn limit(
        &mut self,
        reason: PictureReason,
        limit: u64,
        actual: u64,
        unit: &'static str,
    ) -> Decode {
        self.refusal = Some(PictureFailure::limited(reason, limit, actual, unit));
        if reason == PictureReason::Budget {
            Decode::OverBudget
        } else {
            Decode::Refused(reason)
        }
    }

    /// Charges this page what the cached decode spent.
    fn charge(&mut self, charge: ImageCharge) -> bool {
        if self.bytes + charge.bytes_pre > MAX_PAGE_IMAGE_BYTES {
            self.limit(
                PictureReason::Budget,
                MAX_PAGE_IMAGE_BYTES,
                self.bytes + charge.bytes_pre,
                "bytes",
            );
            return false;
        }
        self.bytes += charge.bytes_pre;
        if self.pixels + charge.pixels > MAX_PAGE_IMAGE_PIXELS {
            self.limit(
                PictureReason::Budget,
                MAX_PAGE_IMAGE_PIXELS,
                self.pixels + charge.pixels,
                "pixels",
            );
            return false;
        }
        if self.reduced + charge.reduced > MAX_PAGE_REDUCED_PIXELS {
            self.limit(
                PictureReason::Budget,
                MAX_PAGE_REDUCED_PIXELS,
                self.reduced + charge.reduced,
                "pixels",
            );
            return false;
        }
        if self.bytes + charge.bytes_post > MAX_PAGE_IMAGE_BYTES {
            self.limit(
                PictureReason::Budget,
                MAX_PAGE_IMAGE_BYTES,
                self.bytes + charge.bytes_post,
                "bytes",
            );
            return false;
        }
        if self.work + charge.work > MAX_PAGE_SVG_WORK {
            self.limit(
                PictureReason::Budget,
                MAX_PAGE_SVG_WORK,
                self.work + charge.work,
                "work",
            );
            return false;
        }
        self.pixels += charge.pixels;
        self.reduced += charge.reduced;
        self.bytes += charge.bytes_post;
        self.work += charge.work;
        true
    }

    /// The bytes behind a source the shared cache has not seen. A `data:`
    /// payload is bounded and charged from its encoded length, before base64
    /// expands it into a buffer. Only `Decoded` and `Refused` are cached: an
    /// over-budget refusal is this page's, and the next page spends its own
    /// budget to retry.
    fn materialize(&mut self, key: u64, source: ImageSource<'_, '_>) -> ImageOutcome {
        self.refusal = None;
        let mut charge = ImageCharge::default();
        let mut quarter_turn = None;
        let decoded = match source {
            ImageSource::Registered(bytes) => {
                quarter_turn = QuarterTurn::read(bytes);
                self.decode(bytes, &mut charge)
            }
            ImageSource::Data(payload) => {
                let padding = payload
                    .as_bytes()
                    .iter()
                    .rev()
                    .take(2)
                    .take_while(|byte| **byte == b'=')
                    .count() as u64;
                let declared = (payload.len() as u64 / 4 * 3).saturating_sub(padding);
                if declared > MAX_DATA_URL_BYTES {
                    self.limit(
                        PictureReason::TooLarge,
                        MAX_DATA_URL_BYTES,
                        declared,
                        "bytes",
                    )
                } else if self.bytes + declared > MAX_PAGE_IMAGE_BYTES {
                    self.limit(
                        PictureReason::Budget,
                        MAX_PAGE_IMAGE_BYTES,
                        self.bytes + declared,
                        "bytes",
                    )
                } else {
                    self.bytes += declared;
                    charge.bytes_pre = declared;
                    match base64::engine::general_purpose::STANDARD.decode(payload) {
                        Ok(bytes) => {
                            quarter_turn = QuarterTurn::read(&bytes);
                            self.decode(&bytes, &mut charge)
                        }
                        Err(_) => Decode::Refused(PictureReason::DecodeFailed),
                    }
                }
            }
        };
        let intrinsic = self.intrinsic.take();
        match decoded {
            Decode::Decoded(pixmap) => {
                let picture = Arc::new(DecodedPicture {
                    pixmap,
                    intrinsic,
                    quarter_turn,
                });
                self.cache.insert(key, Ok(picture.clone()), charge);
                Ok(picture)
            }
            Decode::Smaller(pixmap) => Ok(Arc::new(DecodedPicture {
                pixmap,
                intrinsic,
                quarter_turn,
            })),
            Decode::Refused(reason) => {
                let failure = self
                    .refusal
                    .take()
                    .unwrap_or_else(|| PictureFailure::new(reason));
                self.cache.insert(key, Err(failure), charge);
                Err(failure)
            }
            Decode::OverBudget => Err(self
                .refusal
                .take()
                .unwrap_or_else(|| PictureFailure::new(PictureReason::Budget))),
        }
    }

    fn smaller_source(&mut self, source: ImageSource<'_, '_>) -> Option<Pixmap> {
        match source {
            ImageSource::Registered(bytes) => self.smaller(bytes),
            ImageSource::Data(payload) => {
                let bytes = base64::engine::general_purpose::STANDARD.decode(payload);
                self.smaller(&bytes.ok()?)
            }
        }
    }

    /// A JPEG or PNG the page has no room left for as it is. It is this page's
    /// alone and never cached: the next page may have room for the whole one.
    fn smaller(&mut self, bytes: &[u8]) -> Option<Pixmap> {
        let bytes = ooxml_raster::png_with_end(bytes);
        let (own_width, own_height) = ooxml_raster::downscale::declared_size(&bytes)?;
        let read = self.reduced + u64::from(own_width) * u64::from(own_height);
        if read > MAX_PAGE_REDUCED_PIXELS {
            self.limit(
                PictureReason::Budget,
                MAX_PAGE_REDUCED_PIXELS,
                read,
                "pixels",
            );
            return None;
        }
        let (mut data, width, height) = ooxml_raster::downscale::decode_for_full_page(
            &bytes,
            MAX_IMAGE_BYTES,
            &mut self.reduced,
            &mut self.bytes,
            MAX_PAGE_IMAGE_BYTES,
        )?;
        self.intrinsic = Some((own_width as f32, own_height as f32));
        IMAGE_DECODE_COUNT.fetch_add(1, Ordering::Relaxed);
        ooxml_raster::premultiply_rgba(&mut data);
        Pixmap::from_vec(data, IntSize::from_wh(width, height)?)
    }

    fn smaller_or(&mut self, bytes: &[u8], over: Decode) -> Decode {
        match self.smaller(bytes) {
            Some(pixmap) => {
                self.refusal = None;
                Decode::Smaller(pixmap)
            }
            None => over,
        }
    }

    /// An SVG, or a metafile played into one, rasterized within what the
    /// page's budget has left. A refusal the budget caused is retried by the
    /// next page; one the document caused is cached.
    fn decode_vector(&mut self, bytes: &[u8], charge: &mut ImageCharge) -> Decode {
        let left = MAX_PAGE_IMAGE_PIXELS
            .saturating_sub(self.pixels)
            .min(MAX_PAGE_IMAGE_BYTES.saturating_sub(self.bytes) / 8)
            .min(MAX_IMAGE_PIXELS);
        let work_left = MAX_PAGE_SVG_WORK.saturating_sub(self.work);
        let metafile = ooxml_metafile::is_metafile(bytes);
        let parsed = if metafile {
            let Ok(markup) = ooxml_metafile::to_svg_with_budget(bytes, &mut self.replay) else {
                return Decode::Refused(PictureReason::Metafile);
            };
            let fontdb = if svg::has_text_element(markup.markup.as_bytes()) {
                self.fonts.map(|fonts| self.cache.fontdb_for(fonts))
            } else {
                None
            };
            svg::parse_metafile_within(markup.markup.as_bytes(), left, work_left, fontdb)
        } else {
            svg::parse_within_work(bytes, left, work_left)
        };
        let image = match parsed {
            Ok(image) => image,
            Err(svg::SvgRefusal::RenderTooCostly | svg::SvgRefusal::RasterTooLarge)
                if left < MAX_IMAGE_PIXELS || work_left < svg::MAX_SVG_RENDER_WORK =>
            {
                return Decode::OverBudget;
            }
            Err(_) if metafile => return Decode::Refused(PictureReason::Metafile),
            Err(svg::SvgRefusal::DocumentTooLarge) if bytes.len() > svg::MAX_SVG_BYTES => {
                return self.limit(
                    PictureReason::TooLarge,
                    svg::MAX_SVG_BYTES as u64,
                    bytes.len() as u64,
                    "bytes",
                );
            }
            Err(
                svg::SvgRefusal::RasterTooLarge
                | svg::SvgRefusal::RenderTooCostly
                | svg::SvgRefusal::DocumentTooLarge
                | svg::SvgRefusal::ExpansionTooLarge
                | svg::SvgRefusal::TooDeeplyNested
                | svg::SvgRefusal::TooManyLayers,
            ) => return Decode::Refused(PictureReason::TooLarge),
            Err(
                svg::SvgRefusal::NotSvg | svg::SvgRefusal::Unparsable | svg::SvgRefusal::Panicked,
            ) => return Decode::Refused(PictureReason::DecodeFailed),
            Err(_) => return Decode::Refused(PictureReason::Unsupported),
        };
        let pixels = image.pixels();
        let cost = pixels.saturating_mul(8);
        if pixels > MAX_IMAGE_PIXELS {
            return self.limit(PictureReason::TooLarge, MAX_IMAGE_PIXELS, pixels, "pixels");
        }
        if cost > MAX_IMAGE_BYTES {
            return self.limit(PictureReason::TooLarge, MAX_IMAGE_BYTES, cost, "bytes");
        }
        if self.pixels + pixels > MAX_PAGE_IMAGE_PIXELS {
            return self.limit(
                PictureReason::Budget,
                MAX_PAGE_IMAGE_PIXELS,
                self.pixels + pixels,
                "pixels",
            );
        }
        if self.bytes + cost > MAX_PAGE_IMAGE_BYTES {
            return self.limit(
                PictureReason::Budget,
                MAX_PAGE_IMAGE_BYTES,
                self.bytes + cost,
                "bytes",
            );
        }
        if self.work + image.work() > MAX_PAGE_SVG_WORK {
            return self.limit(
                PictureReason::Budget,
                MAX_PAGE_SVG_WORK,
                self.work + image.work(),
                "work",
            );
        }
        self.pixels += pixels;
        self.bytes += cost;
        self.work += image.work();
        charge.pixels = pixels;
        charge.bytes_post = cost;
        charge.work = image.work();
        IMAGE_DECODE_COUNT.fetch_add(1, Ordering::Relaxed);
        let Ok((mut data, size)) = image.render() else {
            return Decode::Refused(if metafile {
                PictureReason::Metafile
            } else {
                PictureReason::DecodeFailed
            });
        };
        ooxml_raster::premultiply_rgba(&mut data);
        self.intrinsic = Some(image.intrinsic());
        match Pixmap::from_vec(data, size) {
            Some(pixmap) => Decode::Decoded(pixmap),
            None => Decode::Refused(PictureReason::DecodeFailed),
        }
    }

    /// A JPEG or PNG past [`MAX_IMAGE_PIXELS`], decoded at a reduced size. The
    /// page is charged the source pixels the decode reads, beside those of the
    /// pictures it decodes whole, and the bytes it keeps, before it allocates.
    fn decode_reduced(
        &mut self,
        bytes: &[u8],
        width: u32,
        height: u32,
        charge: &mut ImageCharge,
    ) -> Decode {
        let declared = u64::from(width) * u64::from(height);
        let size =
            ooxml_raster::downscale::reduced_size(width, height, MAX_IMAGE_PIXELS).filter(|_| {
                bytes.starts_with(&[0xff, 0xd8]) || bytes.starts_with(b"\x89PNG\r\n\x1a\n")
            });
        let Some((kept_width, kept_height)) = size else {
            return self.limit(
                PictureReason::TooLarge,
                MAX_IMAGE_PIXELS,
                declared,
                "pixels",
            );
        };
        let Some((pixels, cost)) =
            ooxml_raster::downscale::reduced_cost(bytes, width, height, MAX_IMAGE_PIXELS)
        else {
            return Decode::Refused(PictureReason::DecodeFailed);
        };
        if cost > MAX_IMAGE_BYTES {
            return self.limit(PictureReason::TooLarge, MAX_IMAGE_BYTES, cost, "bytes");
        }
        if self.reduced + pixels > MAX_PAGE_REDUCED_PIXELS {
            return self.limit(
                PictureReason::Budget,
                MAX_PAGE_REDUCED_PIXELS,
                self.reduced + pixels,
                "pixels",
            );
        }
        let kept = u64::from(kept_width) * u64::from(kept_height) * 4;
        if self.bytes + kept > MAX_PAGE_IMAGE_BYTES {
            let over = self.limit(
                PictureReason::Budget,
                MAX_PAGE_IMAGE_BYTES,
                self.bytes + kept,
                "bytes",
            );
            return self.smaller_or(bytes, over);
        }
        self.intrinsic = Some((width as f32, height as f32));
        self.reduced += pixels;
        self.bytes += kept;
        charge.reduced = pixels;
        charge.bytes_post = kept;
        IMAGE_DECODE_COUNT.fetch_add(1, Ordering::Relaxed);
        let Some((mut data, width, height)) =
            ooxml_raster::downscale::decode_reduced(bytes, MAX_IMAGE_PIXELS)
        else {
            return Decode::Refused(PictureReason::DecodeFailed);
        };
        ooxml_raster::premultiply_rgba(&mut data);
        match IntSize::from_wh(width, height).and_then(|size| Pixmap::from_vec(data, size)) {
            Some(pixmap) => Decode::Decoded(pixmap),
            None => Decode::Refused(PictureReason::DecodeFailed),
        }
    }

    /// `Decoded` pixels, `Smaller` ones of a JPEG or PNG the page has no room
    /// left for as it is, `Refused` for content this backend will not draw
    /// (bytes it cannot decode, or an image past [`MAX_IMAGE_PIXELS`] or
    /// [`MAX_IMAGE_BYTES`]), or `OverBudget` when the page's decode budget
    /// left is too small, which the next page retries. Declared pixels are charged before the decoder allocates,
    /// so a stream that fails late still costs what it claimed.
    fn decode(&mut self, bytes: &[u8], charge: &mut ImageCharge) -> Decode {
        use image::ImageDecoder as _;

        if bytes.len() as u64 > MAX_IMAGE_BYTES {
            return self.limit(
                PictureReason::TooLarge,
                MAX_IMAGE_BYTES,
                bytes.len() as u64,
                "bytes",
            );
        }
        if ooxml_metafile::is_placeholder_svg(bytes) {
            return Decode::Refused(PictureReason::Metafile);
        }
        if ooxml_metafile::is_metafile(bytes) || svg::looks_like_svg(bytes) {
            return self.decode_vector(bytes, charge);
        }

        let bytes = ooxml_raster::png_with_end(bytes);
        let Some(reader) = image::ImageReader::new(Cursor::new(bytes.as_ref()))
            .with_guessed_format()
            .ok()
        else {
            return Decode::Refused(PictureReason::DecodeFailed);
        };
        if reader.format().is_none() {
            return Decode::Refused(PictureReason::Unsupported);
        }
        if reader.format() == Some(image::ImageFormat::Tiff)
            && ooxml_drawingml::media::tiff_bounded_pixels(&bytes).is_none()
        {
            return Decode::Refused(PictureReason::Unsupported);
        }
        let mut decoder = match reader.into_decoder() {
            Ok(decoder) => decoder,
            Err(image::ImageError::Limits(_)) => {
                return Decode::Refused(PictureReason::TooLarge);
            }
            Err(image::ImageError::Unsupported(_)) => {
                return Decode::Refused(PictureReason::Unsupported);
            }
            Err(_) => return Decode::Refused(PictureReason::DecodeFailed),
        };
        let (declared_width, declared_height) = decoder.dimensions();
        let declared = u64::from(declared_width) * u64::from(declared_height);
        if declared > MAX_IMAGE_PIXELS {
            return self.decode_reduced(&bytes, declared_width, declared_height, charge);
        }
        if self.pixels + declared > MAX_PAGE_IMAGE_PIXELS {
            let over = self.limit(
                PictureReason::Budget,
                MAX_PAGE_IMAGE_PIXELS,
                self.pixels + declared,
                "pixels",
            );
            return self.smaller_or(&bytes, over);
        }
        let cost = decoder
            .total_bytes()
            .saturating_add(declared.saturating_mul(4));
        if cost > MAX_IMAGE_BYTES {
            return self.limit(PictureReason::TooLarge, MAX_IMAGE_BYTES, cost, "bytes");
        }
        if self.bytes + cost > MAX_PAGE_IMAGE_BYTES {
            let over = self.limit(
                PictureReason::Budget,
                MAX_PAGE_IMAGE_BYTES,
                self.bytes + cost,
                "bytes",
            );
            return self.smaller_or(&bytes, over);
        }
        self.pixels += declared;
        self.bytes += cost;
        charge.pixels = declared;
        charge.bytes_post = cost;
        IMAGE_DECODE_COUNT.fetch_add(1, Ordering::Relaxed);
        let image_left = MAX_IMAGE_BYTES.saturating_sub(cost);
        let page_left = MAX_PAGE_IMAGE_BYTES.saturating_sub(self.bytes);
        let limits = decoder_limits(declared_width, declared_height, image_left.min(page_left));
        if let Err(error) = decoder.set_limits(limits) {
            return Decode::Refused(match error {
                image::ImageError::Limits(_) => PictureReason::TooLarge,
                _ => PictureReason::DecodeFailed,
            });
        }
        let decoded = match image::DynamicImage::from_decoder(decoder) {
            Ok(decoded) => decoded,
            Err(image::ImageError::Limits(_)) if page_left < image_left => {
                return Decode::OverBudget;
            }
            Err(image::ImageError::Limits(_)) => {
                return Decode::Refused(PictureReason::TooLarge);
            }
            Err(_) => return Decode::Refused(PictureReason::DecodeFailed),
        };
        let Some(size) = IntSize::from_wh(decoded.width(), decoded.height()) else {
            return Decode::Refused(PictureReason::DecodeFailed);
        };
        let mut data = decoded.into_rgba8().into_raw();
        ooxml_raster::premultiply_rgba(&mut data);
        match Pixmap::from_vec(data, size) {
            Some(pixmap) => Decode::Decoded(pixmap),
            None => Decode::Refused(PictureReason::DecodeFailed),
        }
    }
}

fn image_frame(image: &ImagePrimitive) -> Result<FRect, String> {
    let x = image
        .attrs
        .content_frame
        .as_ref()
        .and_then(|frame| frame.x.as_ref())
        .unwrap_or(&image.x);
    let y = image
        .attrs
        .content_frame
        .as_ref()
        .and_then(|frame| frame.y.as_ref())
        .unwrap_or(&image.y);
    let w = image
        .attrs
        .content_frame
        .as_ref()
        .and_then(|frame| frame.w.as_ref())
        .unwrap_or(&image.w);
    let h = image
        .attrs
        .content_frame
        .as_ref()
        .and_then(|frame| frame.h.as_ref())
        .unwrap_or(&image.h);
    Ok(FRect {
        x: number_f32(x)?,
        y: number_f32(y)?,
        w: number_f32(w)?.max(0.0),
        h: number_f32(h)?.max(0.0),
    })
}

fn image_transform(image: &ImagePrimitive, frame: FRect) -> Result<Transform, String> {
    let center_x = frame.x + frame.w / 2.0;
    let center_y = frame.y + frame.h / 2.0;
    let mut transform = Transform::identity();
    if let Some(rotation) = &image.rotation_deg {
        transform = transform.pre_concat(Transform::from_rotate_at(
            number_f32(rotation)?,
            center_x,
            center_y,
        ));
    }
    let flip_h = image.attrs.image_flip_h == Some(true);
    let flip_v = image.attrs.image_flip_v == Some(true);
    if flip_h || flip_v {
        transform = transform.pre_concat(scale_at(
            if flip_h { -1.0 } else { 1.0 },
            if flip_v { -1.0 } else { 1.0 },
            center_x,
            center_y,
        ));
    }
    Ok(transform)
}

/// The crop mask for one image reference, reused where the geometry repeats.
/// An outer clip mixes into the fill, so a clipped crop is built fresh rather
/// than shared. Only one mask is ever live outside the cache, so the page is
/// charged what the cache holds plus that one, not one charge per reference.
fn crop_mask(
    pixmap: &Pixmap,
    frame: FRect,
    transform: Transform,
    outer: Option<&Mask>,
    masks: &mut MaskCache,
    budget: &mut PageBudget,
) -> Result<Rc<Mask>, String> {
    let bytes = mask_bytes(pixmap.width(), pixmap.height());
    if outer.is_some() {
        budget.charge_masks(masks.bytes.saturating_add(bytes))?;
        return Ok(Rc::new(transformed_rect_mask(
            pixmap, frame, transform, outer,
        )?));
    }
    let key = CropMaskKey::new(pixmap, frame, transform);
    if let Some(mask) = masks.take(key) {
        return Ok(mask);
    }
    budget.charge_masks(masks.bytes.saturating_add(bytes))?;
    let mask = Rc::new(transformed_rect_mask(pixmap, frame, transform, None)?);
    masks.remember(key, mask.clone(), bytes);
    Ok(mask)
}

fn transformed_rect_mask(
    pixmap: &Pixmap,
    frame: FRect,
    transform: Transform,
    outer: Option<&Mask>,
) -> Result<Mask, String> {
    let mut mask = Mask::new(pixmap.width(), pixmap.height())
        .ok_or_else(|| "invalid image crop mask size".to_string())?;
    let rect = Rect::from_xywh(frame.x, frame.y, frame.w, frame.h)
        .ok_or_else(|| "invalid image crop rectangle".to_string())?;
    let path = PathBuilder::from_rect(rect);
    mask.fill_path(&path, FillRule::Winding, true, transform);
    if let Some(outer) = outer {
        for (value, clip) in mask.data_mut().iter_mut().zip(outer.data()) {
            *value = ((u16::from(*value) * u16::from(*clip) + 127) / 255) as u8;
        }
    }
    Ok(mask)
}

fn is_ellipse_image(image: &ImagePrimitive) -> bool {
    image.attrs.image_shape_type.as_deref() == Some("ellipse")
}

/// The ellipse inscribed in an image's frame, clipped by the outer mask if any.
fn ellipse_mask(
    pixmap: &Pixmap,
    frame: FRect,
    transform: Transform,
    outer: Option<&Mask>,
) -> Result<Mask, String> {
    let mut mask = Mask::new(pixmap.width(), pixmap.height())
        .ok_or_else(|| "invalid image ellipse mask size".to_string())?;
    let oval = Rect::from_xywh(frame.x, frame.y, frame.w, frame.h)
        .and_then(PathBuilder::from_oval)
        .ok_or_else(|| "invalid image ellipse".to_string())?;
    mask.fill_path(&oval, FillRule::Winding, true, transform);
    if let Some(outer) = outer {
        for (value, clip) in mask.data_mut().iter_mut().zip(outer.data()) {
            *value = ((u16::from(*value) * u16::from(*clip) + 127) / 255) as u8;
        }
    }
    Ok(mask)
}

#[allow(clippy::too_many_arguments)]
fn paint_image_border(
    pixmap: &mut Pixmap,
    image: &ImagePrimitive,
    frame: FRect,
    transform: Transform,
    mask: Option<&Mask>,
    opacity: f32,
    budget: &mut PageBudget,
) -> Result<(), String> {
    let Some(value) = &image.attrs.border else {
        return Ok(());
    };
    let object = value
        .as_object()
        .ok_or_else(|| "image border must be an object".to_string())?;
    ensure_keys(object, &["width", "color", "style", "dash"], "image border")?;
    let width = object
        .get("width")
        .map(value_f32)
        .transpose()?
        .unwrap_or(0.0);
    if width <= 0.0 {
        return Ok(());
    }
    let color = object
        .get("color")
        .and_then(Value::as_str)
        .unwrap_or("#000000");
    let dash = if let Some(value) = object.get("dash") {
        Some(value_number_array(value)?)
    } else {
        shape_dash_pattern(object.get("style").and_then(Value::as_str), width)?
    };
    let rect = Rect::from_xywh(frame.x, frame.y, frame.w, frame.h)
        .ok_or_else(|| "invalid image border rectangle".to_string())?;
    let path = if is_ellipse_image(image) {
        PathBuilder::from_oval(rect).ok_or_else(|| "invalid image border ellipse".to_string())?
    } else {
        PathBuilder::from_rect(rect)
    };
    let mut paint = Paint::default();
    paint.set_color(color_with_opacity(color, opacity)?);
    paint.anti_alias = true;
    let stroke = stroke_style(width, dash.as_deref(), StrokeStyle::default())?;
    if let Some(dash) = &dash {
        budget.charge_path(dash_segments((frame.w + frame.h) * 2.0, dash))?;
    }
    pixmap.stroke_path(&path, &paint, &stroke, transform, mask);
    Ok(())
}

#[allow(clippy::too_many_arguments)]
fn paint_image_revision(
    pixmap: &mut Pixmap,
    image: &ImagePrimitive,
    frame: FRect,
    transform: Transform,
    mask: Option<&Mask>,
    opacity: f32,
    budget: &mut PageBudget,
) -> Result<(), String> {
    let Some(revision) = &image.attrs.revision else {
        return Ok(());
    };
    if let Some(color) = revision.revision_color.as_deref() {
        let (y, width) = match revision.kind {
            RevisionKind::Ins => (frame.y + frame.h + 3.0, 1.0),
            RevisionKind::Del => (frame.y + frame.h / 2.0, 2.0),
            RevisionKind::Format => return Ok(()),
        };
        return stroke_segment(
            pixmap,
            Segment {
                x1: frame.x,
                y1: y,
                x2: frame.x + frame.w,
                y2: y,
            },
            width,
            color,
            None,
            transform,
            mask,
            opacity,
            StrokeStyle::default(),
            budget,
        );
    }
    let color = match revision.kind {
        RevisionKind::Ins => "rgb(46, 125, 50)",
        RevisionKind::Del => "rgb(198, 40, 40)",
        RevisionKind::Format => "rgb(106, 27, 154)",
    };
    let rect = Rect::from_xywh(frame.x, frame.y, frame.w, frame.h)
        .ok_or_else(|| "invalid image revision rectangle".to_string())?;
    let path = PathBuilder::from_rect(rect);
    let mut paint = Paint::default();
    paint.set_color(color_with_opacity(color, opacity)?);
    paint.anti_alias = true;
    pixmap.stroke_path(
        &path,
        &paint,
        &Stroke {
            width: 2.0,
            ..Stroke::default()
        },
        transform,
        mask,
    );
    if revision.kind == RevisionKind::Del {
        stroke_segment(
            pixmap,
            Segment {
                x1: frame.x,
                y1: frame.y + frame.h,
                x2: frame.x + frame.w,
                y2: frame.y,
            },
            2.0,
            color,
            None,
            transform,
            mask,
            opacity,
            StrokeStyle::default(),
            budget,
        )?;
    }
    Ok(())
}

#[derive(Clone, Copy)]
struct Segment {
    x1: f32,
    y1: f32,
    x2: f32,
    y2: f32,
}

#[derive(Clone, Copy)]
struct StrokeStyle {
    cap: LineCap,
    join: LineJoin,
    miter_limit: f32,
}

impl Default for StrokeStyle {
    fn default() -> Self {
        Self {
            cap: LineCap::Butt,
            join: LineJoin::Miter,
            miter_limit: 4.0,
        }
    }
}

#[allow(clippy::too_many_arguments)]
fn paint_border_recipe(
    pixmap: &mut Pixmap,
    segment: Segment,
    width: f32,
    color: &str,
    style: DisplayBorderStyle,
    secondary_color: Option<&str>,
    dash_override: Option<&[f32]>,
    transform: Transform,
    mask: Option<&Mask>,
    opacity: f32,
    budget: &mut PageBudget,
) -> Result<(), String> {
    match style {
        DisplayBorderStyle::Wave | DisplayBorderStyle::DoubleWave => paint_wave(
            pixmap,
            segment,
            width,
            color,
            style == DisplayBorderStyle::DoubleWave,
            transform,
            mask,
            opacity,
            budget,
        ),
        DisplayBorderStyle::Double
        | DisplayBorderStyle::Triple
        | DisplayBorderStyle::ThinThick
        | DisplayBorderStyle::ThickThin => paint_compound_border(
            pixmap, segment, width, color, style, transform, mask, opacity, budget,
        ),
        DisplayBorderStyle::Groove
        | DisplayBorderStyle::Ridge
        | DisplayBorderStyle::Inset
        | DisplayBorderStyle::Outset => paint_three_d_border(
            pixmap,
            segment,
            width,
            color,
            secondary_color,
            style,
            transform,
            mask,
            opacity,
        ),
        _ => {
            let dash = if let Some(dash) = dash_override {
                Some(dash.to_vec())
            } else {
                border_dash(style, width)
            };
            stroke_segment(
                pixmap,
                segment,
                width,
                color,
                dash.as_deref(),
                transform,
                mask,
                opacity,
                StrokeStyle::default(),
                budget,
            )
        }
    }
}

#[allow(clippy::too_many_arguments)]
fn stroke_segment(
    pixmap: &mut Pixmap,
    segment: Segment,
    width: f32,
    color: &str,
    dash: Option<&[f32]>,
    transform: Transform,
    mask: Option<&Mask>,
    opacity: f32,
    style: StrokeStyle,
    budget: &mut PageBudget,
) -> Result<(), String> {
    let stroke = stroke_style(width, dash, style)?;
    if let Some(dash) = dash {
        budget.charge_path(dash_segments(segment_length(segment), dash))?;
    }
    let mut builder = PathBuilder::new();
    builder.move_to(segment.x1, segment.y1);
    builder.line_to(segment.x2, segment.y2);
    let path = builder
        .finish()
        .ok_or_else(|| "line has no drawable segment".to_string())?;
    let mut paint = Paint::default();
    paint.set_color(color_with_opacity(color, opacity)?);
    paint.anti_alias = true;
    pixmap.stroke_path(&path, &paint, &stroke, transform, mask);
    Ok(())
}

fn segment_length(segment: Segment) -> f32 {
    (segment.x2 - segment.x1).hypot(segment.y2 - segment.y1)
}

/// Subpaths a dash pattern expands a path of this length into, counted the way
/// tiny-skia counts them before it builds them. The length comes off the
/// display list, so it is charged before the expansion allocates.
fn dash_segments(length: f32, dash: &[f32]) -> u64 {
    let period = f64::from(dash.iter().sum::<f32>());
    let intervals = (dash.len() / 2).max(1) as f64;
    let count = (f64::from(length) * intervals / period).ceil();
    if count.is_nan() || count == f64::INFINITY {
        return u64::MAX;
    }
    if count <= 0.0 {
        return 0;
    }
    count.min(u64::MAX as f64) as u64
}

fn stroke_style(width: f32, dash: Option<&[f32]>, style: StrokeStyle) -> Result<Stroke, String> {
    if !width.is_finite() || width < 0.0 {
        return Err("stroke width must be finite and non-negative".to_string());
    }
    let dash = dash
        .map(|values| {
            StrokeDash::new(values.to_vec(), 0.0)
                .ok_or_else(|| "invalid stroke dash pattern".to_string())
        })
        .transpose()?;
    Ok(Stroke {
        width,
        miter_limit: style.miter_limit,
        line_cap: style.cap,
        line_join: style.join,
        dash,
    })
}

fn border_dash(style: DisplayBorderStyle, width: f32) -> Option<Vec<f32>> {
    match style {
        DisplayBorderStyle::Dotted => Some(vec![width.max(1.0), (width * 1.5).max(1.5)]),
        DisplayBorderStyle::Dashed => Some(vec![(width * 4.0).max(2.0), (width * 2.0).max(2.0)]),
        DisplayBorderStyle::DashDot => Some(vec![width * 4.0, width * 1.5, width, width * 1.5]),
        DisplayBorderStyle::DashDotDot => Some(vec![
            width * 4.0,
            width * 1.5,
            width,
            width * 1.5,
            width,
            width * 1.5,
        ]),
        _ => None,
    }
}

#[allow(clippy::too_many_arguments)]
fn paint_compound_border(
    pixmap: &mut Pixmap,
    segment: Segment,
    width: f32,
    color: &str,
    style: DisplayBorderStyle,
    transform: Transform,
    mask: Option<&Mask>,
    opacity: f32,
    budget: &mut PageBudget,
) -> Result<(), String> {
    let (normal_x, normal_y) = segment_normal(segment);
    let strokes = match style {
        DisplayBorderStyle::Triple => vec![
            (-width, (width / 3.0).max(0.5)),
            (0.0, (width / 3.0).max(0.5)),
            (width, (width / 3.0).max(0.5)),
        ],
        DisplayBorderStyle::ThinThick => vec![
            (-width * 0.45, (width * 0.25).max(0.5)),
            (width * 0.3, (width * 0.55).max(0.75)),
        ],
        DisplayBorderStyle::ThickThin => vec![
            (-width * 0.3, (width * 0.55).max(0.75)),
            (width * 0.45, (width * 0.25).max(0.5)),
        ],
        DisplayBorderStyle::Double => vec![
            (-width / 2.0, (width / 3.0).max(0.5)),
            (width / 2.0, (width / 3.0).max(0.5)),
        ],
        _ => return Err("invalid compound border style".to_string()),
    };
    for (offset, stroke_width) in strokes {
        stroke_segment(
            pixmap,
            Segment {
                x1: segment.x1 + normal_x * offset,
                y1: segment.y1 + normal_y * offset,
                x2: segment.x2 + normal_x * offset,
                y2: segment.y2 + normal_y * offset,
            },
            stroke_width,
            color,
            None,
            transform,
            mask,
            opacity,
            StrokeStyle::default(),
            budget,
        )?;
    }
    Ok(())
}

#[allow(clippy::too_many_arguments)]
fn paint_wave(
    pixmap: &mut Pixmap,
    segment: Segment,
    width: f32,
    color: &str,
    double: bool,
    transform: Transform,
    mask: Option<&Mask>,
    opacity: f32,
    budget: &mut PageBudget,
) -> Result<(), String> {
    let dx = segment.x2 - segment.x1;
    let dy = segment.y2 - segment.y1;
    let length = dx.hypot(dy);
    if length == 0.0 {
        return Ok(());
    }
    let tangent_x = dx / length;
    let tangent_y = dy / length;
    let normal_x = -tangent_y;
    let normal_y = tangent_x;
    let wavelength = (width * 4.0).max(4.0);
    let amplitude = width.max(1.0);
    let lanes: &[f32] = if double { &[-1.0, 1.0] } else { &[0.0] };
    budget.charge_path(wave_segments(length, wavelength).saturating_mul(lanes.len() as u64))?;
    let mut paint = Paint::default();
    paint.set_color(color_with_opacity(color, opacity)?);
    paint.anti_alias = true;
    for lane_factor in lanes {
        let lane = lane_factor * amplitude;
        let mut builder = PathBuilder::new();
        builder.move_to(segment.x1 + normal_x * lane, segment.y1 + normal_y * lane);
        let mut distance = 0.0;
        let mut sign = 1.0;
        while distance < length {
            let next = length.min(distance + wavelength / 2.0);
            let midpoint = (distance + next) / 2.0;
            builder.quad_to(
                segment.x1 + tangent_x * midpoint + normal_x * (lane + amplitude * sign),
                segment.y1 + tangent_y * midpoint + normal_y * (lane + amplitude * sign),
                segment.x1 + tangent_x * next + normal_x * lane,
                segment.y1 + tangent_y * next + normal_y * lane,
            );
            distance = next;
            sign = -sign;
        }
        let path = builder
            .finish()
            .ok_or_else(|| "wave border has no drawable path".to_string())?;
        pixmap.stroke_path(
            &path,
            &paint,
            &Stroke {
                width: (width / if double { 2.0 } else { 1.0 }).max(0.5),
                ..Stroke::default()
            },
            transform,
            mask,
        );
    }
    Ok(())
}

/// Quadratics one lane of a wave expands into. The length is a number off the
/// display list, so it is charged before the path builder grows to hold it.
/// Two individually finite coordinates subtract to an infinite length, which
/// nothing can afford: the loop that walks it never reaches its end.
fn wave_segments(length: f32, wavelength: f32) -> u64 {
    let steps = (f64::from(length) / f64::from(wavelength / 2.0)).ceil();
    if steps.is_nan() || steps == f64::INFINITY {
        return u64::MAX;
    }
    if steps <= 0.0 {
        return 0;
    }
    steps.min(u64::MAX as f64) as u64
}

#[allow(clippy::too_many_arguments)]
fn paint_three_d_border(
    pixmap: &mut Pixmap,
    segment: Segment,
    width: f32,
    color: &str,
    secondary_color: Option<&str>,
    style: DisplayBorderStyle,
    transform: Transform,
    mask: Option<&Mask>,
    opacity: f32,
) -> Result<(), String> {
    let base = parse_color(color)?;
    let light = secondary_color
        .map(parse_color)
        .transpose()?
        .unwrap_or_else(|| mix_color(base, Color::WHITE, 0.55));
    let dark = mix_color(base, Color::BLACK, 0.45);
    let reverse = matches!(
        style,
        DisplayBorderStyle::Ridge | DisplayBorderStyle::Outset
    );
    let first = if reverse { light } else { dark };
    let second = if reverse { dark } else { light };
    let (normal_x, normal_y) = segment_normal(segment);
    let offset = width / 4.0;
    for (lane, lane_color) in [(-offset, first), (offset, second)] {
        stroke_segment_color(
            pixmap,
            Segment {
                x1: segment.x1 + normal_x * lane,
                y1: segment.y1 + normal_y * lane,
                x2: segment.x2 + normal_x * lane,
                y2: segment.y2 + normal_y * lane,
            },
            (width / 2.0).max(0.5),
            lane_color,
            transform,
            mask,
            opacity,
        )?;
    }
    Ok(())
}

fn stroke_segment_color(
    pixmap: &mut Pixmap,
    segment: Segment,
    width: f32,
    mut color: Color,
    transform: Transform,
    mask: Option<&Mask>,
    opacity: f32,
) -> Result<(), String> {
    color.apply_opacity(opacity);
    let mut builder = PathBuilder::new();
    builder.move_to(segment.x1, segment.y1);
    builder.line_to(segment.x2, segment.y2);
    let path = builder
        .finish()
        .ok_or_else(|| "line has no drawable segment".to_string())?;
    let mut paint = Paint::default();
    paint.set_color(color);
    paint.anti_alias = true;
    pixmap.stroke_path(
        &path,
        &paint,
        &Stroke {
            width,
            ..Stroke::default()
        },
        transform,
        mask,
    );
    Ok(())
}

fn segment_normal(segment: Segment) -> (f32, f32) {
    let dx = segment.x2 - segment.x1;
    let dy = segment.y2 - segment.y1;
    let length = dx.hypot(dy).max(f32::EPSILON);
    (-dy / length, dx / length)
}

fn shape_dash_pattern(name: Option<&str>, width: f32) -> Result<Option<Vec<f32>>, String> {
    let Some(name) = name else {
        return Ok(None);
    };
    let pattern = match name {
        "" | "solid" => Vec::new(),
        "dot" | "dotted" | "sysDot" => vec![width.max(1.0), (width * 2.0).max(2.0)],
        "dash" | "dashed" | "dashSmallGap" | "sysDash" => {
            vec![(width * 3.0).max(2.0), (width * 2.0).max(2.0)]
        }
        "lgDash" | "dashLong" | "dashLongHeavy" => {
            vec![(width * 6.0).max(4.0), (width * 2.0).max(2.0)]
        }
        "dashDot" | "lgDashDot" | "sysDashDot" | "dashDotHeavy" => vec![
            (width * 3.0).max(2.0),
            (width * 2.0).max(2.0),
            width,
            (width * 2.0).max(2.0),
        ],
        "dashDotDot" | "lgDashDotDot" | "sysDashDotDot" | "dashDotDotHeavy" => vec![
            (width * 3.0).max(2.0),
            (width * 2.0).max(2.0),
            width,
            (width * 2.0).max(2.0),
            width,
            (width * 2.0).max(2.0),
        ],
        other => return Err(format!("unsupported shape dash style: {other}")),
    };
    Ok((!pattern.is_empty()).then_some(pattern))
}

fn paint_page_border(
    pixmap: &mut Pixmap,
    border: &PageBorderPrimitive,
    budget: &mut PageBudget,
    transform: Transform,
) -> Result<(), String> {
    let x = number_f32(&border.x)?;
    let y = number_f32(&border.y)?;
    let w = number_f32(&border.w)?;
    let h = number_f32(&border.h)?;
    if let Some(side) = &border.top {
        paint_page_border_side(
            pixmap,
            Segment {
                x1: x,
                y1: y,
                x2: x + w,
                y2: y,
            },
            side,
            budget,
            transform,
        )?;
    }
    if let Some(side) = &border.right {
        paint_page_border_side(
            pixmap,
            Segment {
                x1: x + w,
                y1: y,
                x2: x + w,
                y2: y + h,
            },
            side,
            budget,
            transform,
        )?;
    }
    if let Some(side) = &border.bottom {
        paint_page_border_side(
            pixmap,
            Segment {
                x1: x,
                y1: y + h,
                x2: x + w,
                y2: y + h,
            },
            side,
            budget,
            transform,
        )?;
    }
    if let Some(side) = &border.left {
        paint_page_border_side(
            pixmap,
            Segment {
                x1: x,
                y1: y,
                x2: x,
                y2: y + h,
            },
            side,
            budget,
            transform,
        )?;
    }
    Ok(())
}

fn paint_page_border_side(
    pixmap: &mut Pixmap,
    segment: Segment,
    side: &PageBorderSide,
    budget: &mut PageBudget,
    transform: Transform,
) -> Result<(), String> {
    let style = match side.style.as_str() {
        "solid" => DisplayBorderStyle::Solid,
        "double" => DisplayBorderStyle::Double,
        "dotted" => DisplayBorderStyle::Dotted,
        "dashed" => DisplayBorderStyle::Dashed,
        "groove" => DisplayBorderStyle::Groove,
        "ridge" => DisplayBorderStyle::Ridge,
        "inset" => DisplayBorderStyle::Inset,
        "outset" => DisplayBorderStyle::Outset,
        other => return Err(format!("unsupported page border style: {other}")),
    };
    paint_border_recipe(
        pixmap,
        segment,
        number_f32(&side.width)?.max(0.5),
        &side.color,
        style,
        None,
        None,
        transform,
        None,
        1.0,
        budget,
    )
}

fn primitive_attrs(primitive: &Primitive) -> &DocAttrs {
    match primitive {
        Primitive::Text(value) => &value.attrs,
        Primitive::GlyphRun(value) => &value.attrs,
        Primitive::Rect(value) => &value.attrs,
        Primitive::Line(value) => &value.attrs,
        Primitive::Image(value) => &value.attrs,
        Primitive::Shape(value) => &value.attrs,
        Primitive::Decoration(value) => &value.attrs,
    }
}

fn validate_visual_attrs(primitive: &Primitive, attrs: &DocAttrs) -> Result<(), String> {
    let is_text = matches!(primitive, Primitive::Text(_));
    let is_glyph = matches!(primitive, Primitive::GlyphRun(_));
    let is_image = matches!(primitive, Primitive::Image(_));
    let is_shape = matches!(primitive, Primitive::Shape(_));
    let is_decoration = matches!(primitive, Primitive::Decoration(_));
    if !is_image
        && (attrs.image_flip_h == Some(true)
            || attrs.image_flip_v == Some(true)
            || attrs.content_frame.is_some()
            || attrs.border.is_some())
    {
        return Err("image visual fields are attached to a non-image primitive".to_string());
    }
    if !is_shape
        && (attrs.fill_paint.is_some()
            || attrs.stroke_paint.is_some()
            || attrs.effect_extent.is_some()
            || attrs.drawing_scene.is_some()
            || attrs.text_body_properties.is_some())
    {
        return Err("shape visual fields are attached to a non-shape primitive".to_string());
    }
    if !is_image && !is_shape && !attrs.effects.is_empty() {
        return Err("effects are attached to an unsupported primitive".to_string());
    }
    if !is_decoration && attrs.style.is_some() {
        return Err("decoration style is attached to a non-decoration primitive".to_string());
    }
    if !is_text && !is_glyph && attrs.leader_glyphs.is_some() {
        return Err("leaderGlyphs are attached to a non-text primitive".to_string());
    }
    if !is_text && !is_glyph && attrs.modern_effects.is_some() {
        return Err("modernEffects are attached to a non-text primitive".to_string());
    }
    if !is_glyph && attrs.fallback_font.is_some() {
        return Err("fallbackFont is attached to a non-glyph primitive".to_string());
    }
    Ok(())
}

fn primitive_opacity(primitive: &Primitive) -> Result<f32, String> {
    let attrs = primitive_attrs(primitive);
    let own = match primitive {
        Primitive::Text(value) => {
            if value.hidden && value.opacity.is_none() {
                Some(0.4)
            } else {
                value.opacity.as_ref().map(number_f32).transpose()?
            }
        }
        Primitive::GlyphRun(value) => {
            if value.hidden && value.opacity.is_none() {
                Some(0.4)
            } else {
                value.opacity.as_ref().map(number_f32).transpose()?
            }
        }
        Primitive::Line(value) => value.opacity.as_ref().map(number_f32).transpose()?,
        Primitive::Image(value) => value.opacity.as_ref().map(number_f32).transpose()?,
        Primitive::Rect(_) | Primitive::Shape(_) | Primitive::Decoration(_) => None,
    }
    .unwrap_or(1.0)
    .clamp(0.0, 1.0);
    let flattened = attrs
        .primitive_opacity
        .as_ref()
        .map(number_f32)
        .transpose()?
        .unwrap_or(1.0)
        .clamp(0.0, 1.0);
    let group = attrs
        .clip_group
        .as_ref()
        .and_then(|group| group.opacity.as_ref())
        .map(number_f32)
        .transpose()?
        .unwrap_or(1.0)
        .clamp(0.0, 1.0);
    Ok(own * flattened * group)
}

fn clip_rect(attrs: &DocAttrs) -> Result<Option<FRect>, String> {
    let Some(clip) = attrs
        .clip_group
        .as_ref()
        .and_then(|group| group.clip.as_ref())
    else {
        return Ok(None);
    };
    Ok(Some(FRect {
        x: clip.x.as_ref().map(number_f32).transpose()?.unwrap_or(0.0),
        y: clip.y.as_ref().map(number_f32).transpose()?.unwrap_or(0.0),
        w: clip
            .w
            .as_ref()
            .map(number_f32)
            .transpose()?
            .unwrap_or(0.0)
            .max(0.0),
        h: clip
            .h
            .as_ref()
            .map(number_f32)
            .transpose()?
            .unwrap_or(0.0)
            .max(0.0),
    }))
}

#[derive(Default)]
struct ClipSurface {
    rect: Option<FRect>,
    origin: (i32, i32),
    size: (u32, u32),
    pixmap: Option<Pixmap>,
    mask: Option<Mask>,
    dirty: Option<IntRect>,
    columns: Vec<u8>,
}

/// past this many pixels f32 pixel centers and the tiler's rect translations
/// stop being exact, so a cropped composite could shift; such targets
/// composite the whole surface.
const F32_EXACT_PIXELS: u32 = 1 << 23;

impl ClipSurface {
    /// The surface to allocate for a clip this size, or `None` to keep the one
    /// already there. Every clipped primitive clears and blits the whole
    /// surface, so a surface kept far larger than the clip it now serves costs
    /// more than reallocating it: one page-sized clip early on would otherwise
    /// charge every small clip after it for the whole page.
    fn resize(&self, width: u32, height: u32) -> Option<(u32, u32)> {
        let Some(pixmap) = &self.pixmap else {
            return Some((width, height));
        };
        if self.size.0 < width || self.size.1 < height {
            return Some((self.size.0.max(width), self.size.1.max(height)));
        }
        let held = u64::from(pixmap.width()).saturating_mul(u64::from(pixmap.height()));
        let needed = u64::from(width).saturating_mul(u64::from(height));
        (held > needed.saturating_mul(CLIP_SURFACE_SLACK)).then_some((width, height))
    }

    fn paint<'k, F>(
        &mut self,
        target: &mut Pixmap,
        clip: FRect,
        scratch: &mut Scratch<'k>,
        painter: F,
    ) -> Result<(), String>
    where
        F: FnOnce(&mut Pixmap, &mut Scratch<'k>, Transform, Option<&Mask>) -> Result<(), String>,
    {
        let Some(clip) = clipped_to_target(clip, target.width(), target.height()) else {
            return Ok(());
        };
        if self.rect != Some(clip) {
            let origin_x = clip.x.floor() as i32;
            let origin_y = clip.y.floor() as i32;
            let width = ((clip.x + clip.w).ceil() as i32 - origin_x) as u32;
            let height = ((clip.y + clip.h).ceil() as i32 - origin_y) as u32;
            if let Some(size) = self.resize(width, height) {
                scratch.budget.charge_clips(
                    u64::from(size.0)
                        .saturating_mul(u64::from(size.1))
                        .saturating_mul(CLIP_BYTES_PER_PIXEL),
                )?;
                self.pixmap = Some(
                    Pixmap::new(size.0, size.1).ok_or_else(|| "invalid clip size".to_string())?,
                );
                self.mask = Some(
                    Mask::new(size.0, size.1)
                        .ok_or_else(|| "invalid clip mask size".to_string())?,
                );
                self.size = size;
                self.dirty = None;
            }
            let mask = self
                .mask
                .as_mut()
                .ok_or_else(|| "clip mask is unavailable".to_string())?;
            let rect = Rect::from_xywh(
                clip.x - origin_x as f32,
                clip.y - origin_y as f32,
                clip.w,
                clip.h,
            )
            .ok_or_else(|| "invalid clip rectangle".to_string())?;
            let path = PathBuilder::from_rect(rect);
            mask.clear();
            mask.fill_path(&path, FillRule::Winding, true, Transform::identity());
            self.rect = Some(clip);
            self.origin = (origin_x, origin_y);
        }
        let pixmap = self
            .pixmap
            .as_mut()
            .ok_or_else(|| "clip surface is unavailable".to_string())?;
        if let Some(dirty) = self.dirty.take() {
            clear(pixmap, dirty);
        }
        let whole = IntRect::from_xywh(0, 0, pixmap.width(), pixmap.height());
        self.dirty = whole;
        let transform = Transform::from_translate(-(self.origin.0 as f32), -(self.origin.1 as f32));
        painter(pixmap, scratch, transform, self.mask.as_ref())?;
        if target.width().max(target.height()) <= F32_EXACT_PIXELS {
            self.dirty = painted_rect(pixmap, &mut self.columns);
        }
        let Some(dirty) = self.dirty else {
            return Ok(());
        };
        let rect = Rect::from_xywh(
            (dirty.x() + self.origin.0) as f32,
            (dirty.y() + self.origin.1) as f32,
            dirty.width() as f32,
            dirty.height() as f32,
        )
        .ok_or_else(|| "invalid clip composite".to_string())?;
        let paint = Paint {
            shader: tiny_skia::Pattern::new(
                pixmap.as_ref(),
                SpreadMode::Pad,
                FilterQuality::Nearest,
                1.0,
                Transform::from_translate(self.origin.0 as f32, self.origin.1 as f32),
            ),
            anti_alias: false,
            ..Paint::default()
        };
        target.fill_rect(rect, &paint, Transform::identity(), None);
        Ok(())
    }
}

/// the smallest rect holding every non-transparent pixel of `pixmap`. Only
/// that part is composited and later cleared: the transparent rest would
/// composite as a no-op.
fn painted_rect(pixmap: &Pixmap, columns: &mut Vec<u8>) -> Option<IntRect> {
    let stride = pixmap.width() as usize * 4;
    columns.clear();
    columns.resize(stride, 0);
    let (mut top, mut bottom) = (None, 0);
    for (y, row) in pixmap.data().chunks_exact(stride).enumerate() {
        if row.iter().fold(0, |acc, &byte| acc | byte) == 0 {
            continue;
        }
        top.get_or_insert(y);
        bottom = y + 1;
        for (column, &byte) in columns.iter_mut().zip(row) {
            *column |= byte;
        }
    }
    let top = top?;
    let left = columns.iter().position(|&byte| byte != 0)? / 4;
    let right = columns.iter().rposition(|&byte| byte != 0)? / 4 + 1;
    IntRect::from_ltrb(left as i32, top as i32, right as i32, bottom as i32)
}

fn clear(pixmap: &mut Pixmap, rect: IntRect) {
    let stride = pixmap.width() as usize * 4;
    let (left, right) = (rect.left() as usize * 4, rect.right() as usize * 4);
    let data = pixmap.data_mut();
    for row in rect.top() as usize..rect.bottom() as usize {
        data[row * stride + left..row * stride + right].fill(0);
    }
}

fn clipped_to_target(clip: FRect, width: u32, height: u32) -> Option<FRect> {
    ooxml_raster::clipped_to_target(
        ooxml_raster::RasterRect {
            x: clip.x,
            y: clip.y,
            w: clip.w,
            h: clip.h,
        },
        width,
        height,
    )
    .map(|clip| FRect {
        x: clip.x,
        y: clip.y,
        w: clip.w,
        h: clip.h,
    })
}

pub(crate) fn primitive_visual_transform(
    rect: FRect,
    rotation: Option<&Number>,
    horizontal_scale: Option<&Number>,
) -> Result<Transform, String> {
    let mut transform = Transform::identity();
    if let Some(rotation) = rotation {
        transform = transform.pre_concat(Transform::from_rotate_at(
            number_f32(rotation)?,
            rect.x + rect.w / 2.0,
            rect.y + rect.h / 2.0,
        ));
    }
    if let Some(horizontal_scale) = horizontal_scale {
        let scale = number_f32(horizontal_scale)? / 100.0;
        if scale <= 0.0 {
            return Err("horizontalScale must be positive".to_string());
        }
        transform = transform.pre_concat(scale_at(scale, 1.0, rect.x, rect.y + rect.h / 2.0));
    }
    Ok(transform)
}

fn scale_at(scale_x: f32, scale_y: f32, x: f32, y: f32) -> Transform {
    Transform::from_translate(x, y)
        .pre_concat(Transform::from_scale(scale_x, scale_y))
        .pre_concat(Transform::from_translate(-x, -y))
}

fn primitive_rect(
    x: &Number,
    y: &Number,
    w: &Number,
    h: &Number,
    name: &str,
) -> Result<Rect, String> {
    let w = number_f32(w)?;
    let h = number_f32(h)?;
    if w < 0.0 || h < 0.0 {
        return Err(format!("{name} dimensions must be non-negative"));
    }
    Rect::from_xywh(number_f32(x)?, number_f32(y)?, w, h).ok_or_else(|| format!("invalid {name}"))
}

pub(crate) fn number_f32(number: &Number) -> Result<f32, String> {
    let value = number
        .as_f64()
        .ok_or_else(|| "display-list number is not finite".to_string())? as f32;
    value
        .is_finite()
        .then_some(value)
        .ok_or_else(|| "display-list number is outside the raster coordinate range".to_string())
}

fn value_f32(value: &Value) -> Result<f32, String> {
    let value = value
        .as_f64()
        .ok_or_else(|| "visual field must be a number".to_string())? as f32;
    value
        .is_finite()
        .then_some(value)
        .ok_or_else(|| "visual field is outside the raster coordinate range".to_string())
}

fn number_slice(values: &[Number]) -> Result<Vec<f32>, String> {
    values.iter().map(number_f32).collect()
}

fn value_number_array(value: &Value) -> Result<Vec<f32>, String> {
    value
        .as_array()
        .ok_or_else(|| "visual field must be a number array".to_string())?
        .iter()
        .map(value_f32)
        .collect()
}

/// The surface cap the published entry points enforce for themselves, so a
/// consumer of this crate is bounded without a facade in front of it.
fn validate_page_surface(width: u32, height: u32) -> Result<(), String> {
    if width > MAX_PAGE_DIM || height > MAX_PAGE_DIM {
        return Err(format!(
            "page is {width}x{height}px, past the {MAX_PAGE_DIM}px per-side cap"
        ));
    }
    if u64::from(width) * u64::from(height) > MAX_PAGE_PIXELS {
        return Err(format!(
            "page is {width}x{height}px, past the {MAX_PAGE_PIXELS}-pixel surface cap"
        ));
    }
    Ok(())
}

fn scaled_page_dimension(number: &Number, name: &str, scale: f32) -> Result<u32, String> {
    if scale == 1.0 {
        return page_dimension(number, name);
    }
    let value = number.as_f64().ok_or_else(|| format!("invalid {name}"))? * f64::from(scale);
    if !value.is_finite() || value <= 0.0 || value.ceil() > f64::from(u32::MAX) {
        return Err(format!("invalid scaled {name}"));
    }
    Ok(value.ceil() as u32)
}

fn page_dimension(number: &Number, name: &str) -> Result<u32, String> {
    let value = number_f32(number)?;
    if value <= 0.0 || value.ceil() > u32::MAX as f32 {
        return Err(format!("{name} must be finite and positive"));
    }
    Ok((value.ceil() as u32).max(1))
}

fn solid_paint(color: &str, opacity: f32) -> Result<Paint<'static>, String> {
    let mut paint = Paint::default();
    paint.set_color(color_with_opacity(color, opacity)?);
    paint.anti_alias = true;
    Ok(paint)
}

fn vml_color(value: &str) -> Option<&'static str> {
    const NAMES: [(&str, &str); 16] = [
        ("black", "#000000"),
        ("silver", "#c0c0c0"),
        ("gray", "#808080"),
        ("white", "#ffffff"),
        ("maroon", "#800000"),
        ("red", "#ff0000"),
        ("purple", "#800080"),
        ("fuchsia", "#ff00ff"),
        ("green", "#008000"),
        ("lime", "#00ff00"),
        ("olive", "#808000"),
        ("yellow", "#ffff00"),
        ("navy", "#000080"),
        ("blue", "#0000ff"),
        ("teal", "#008080"),
        ("aqua", "#00ffff"),
    ];
    NAMES
        .iter()
        .find(|(name, _)| name.eq_ignore_ascii_case(value.trim()))
        .map(|(_, hex)| *hex)
}

pub(crate) fn parse_color(value: &str) -> Result<Color, String> {
    parse_css_color(vml_color(value).unwrap_or(value))
}

pub(crate) fn color_with_opacity(value: &str, opacity: f32) -> Result<Color, String> {
    let mut color = parse_color(value)?;
    color.apply_opacity(opacity.clamp(0.0, 1.0));
    Ok(color)
}

fn mix_color(left: Color, right: Color, amount: f32) -> Color {
    let amount = amount.clamp(0.0, 1.0);
    Color::from_rgba(
        left.red() + (right.red() - left.red()) * amount,
        left.green() + (right.green() - left.green()) * amount,
        left.blue() + (right.blue() - left.blue()) * amount,
        left.alpha() + (right.alpha() - left.alpha()) * amount,
    )
    .unwrap_or(left)
}

fn ensure_keys(
    object: &serde_json::Map<String, Value>,
    allowed: &[&str],
    context: &str,
) -> Result<(), String> {
    if let Some(key) = object.keys().find(|key| !allowed.contains(&key.as_str())) {
        return Err(format!("unsupported {context} field: {key}"));
    }
    Ok(())
}

#[cfg(test)]
mod tests {
    use super::*;
    use serde_json::json;

    #[test]
    fn overlapping_clipped_dashes_preserve_stroke_opacity() {
        let scene: DisplayList = serde_json::from_value(json!({
            "pages": [{
                "pageIndex": 0, "width": 32, "height": 16,
                "primitives": [{
                    "kind": "shape", "x": 0, "y": 0, "w": 32, "h": 16,
                    "geometryPath": [
                        {"type": "move", "x": 8, "y": 8},
                        {"type": "line", "x": 104, "y": 8},
                        {"type": "line", "x": 8, "y": 8}
                    ],
                    "strokePaint": {"color": "#ff000080", "width": 4, "customDash": [2, 1]}
                }]
            }]
        }))
        .unwrap();
        let png = render_png(
            &scene,
            0,
            &RenderResources::new(&FontStore::new(), &FontChains::new(), &ImageMap::new()),
        )
        .unwrap();
        let single = picture_pixel(&png, 10, 8);
        assert!((126..=128).contains(&single[1]));
        assert_eq!(picture_pixel(&png, 14, 8), single);
        assert_eq!(picture_pixel(&png, 18, 8), single);
    }

    #[test]
    fn off_page_dashed_connector_exports_with_its_original_dash_phase() {
        let scene: DisplayList = serde_json::from_value(json!({
            "pages": [{
                "pageIndex": 0, "width": 192, "height": 160,
                "primitives": [{
                    "kind": "shape", "x": 32, "y": 24, "w": 96, "h": 96,
                    "geometryPath": [
                        {"type": "move", "x": 32, "y": 24},
                        {"type": "line", "x": 96000032, "y": 24},
                        {"type": "line", "x": 96000032, "y": 120},
                        {"type": "line", "x": 128, "y": 120}
                    ],
                    "strokePaint": {"color": "#ff0000", "width": 4, "customDash": [2, 1]}
                }]
            }]
        }))
        .unwrap();
        let png = render_png(
            &scene,
            0,
            &RenderResources::new(&FontStore::new(), &FontChains::new(), &ImageMap::new()),
        )
        .unwrap();
        assert_eq!(picture_pixel(&png, 160, 120), [255, 0, 0, 255]);
        assert_eq!(picture_pixel(&png, 154, 120), [255, 255, 255, 255]);
    }

    #[test]
    fn shape_line_ends_point_back_along_the_outline() {
        assert!(line_end(Some(&json!({"type": "none"}))).unwrap().is_none());
        let end = line_end(Some(
            &json!({"type": "triangle", "width": null, "length": "lg"}),
        ))
        .unwrap()
        .unwrap();
        assert_eq!((end.width, end.length), (2.0, 6.0));
        let commands: Vec<ShapePathCommand> = serde_json::from_value(json!([
            {"type": "move", "x": 0, "y": 0},
            {"type": "line", "x": 10, "y": 0}
        ]))
        .unwrap();
        let [start, next, previous, tip] = path_endpoints(&commands).unwrap().unwrap();
        assert_eq!((start, next), ((0.0, 0.0), (10.0, 0.0)));
        let (path, open) = line_end_path(&end, tip, previous, 2.0).unwrap();
        assert!(!open);
        let bounds = path.bounds();
        for (actual, expected) in [
            (bounds.left(), -2.0),
            (bounds.right(), 10.0),
            (bounds.top(), -4.0),
            (bounds.bottom(), 4.0),
        ] {
            assert!((actual - expected).abs() < 1e-4, "{actual} != {expected}");
        }
        let arrow = line_end(Some(&json!({"type": "arrow"}))).unwrap().unwrap();
        assert!(line_end_path(&arrow, tip, previous, 2.0).unwrap().1);
    }

    #[test]
    fn connector_line_ends_follow_the_first_and_last_nonzero_tangents() {
        for (preset, commands, expected) in [
            (
                "bentConnector2",
                json!([
                    {"type": "move", "x": 0, "y": 0},
                    {"type": "line", "x": 100, "y": 0},
                    {"type": "line", "x": 100, "y": 0}
                ]),
                [(0.0, 0.0), (100.0, 0.0), (0.0, 0.0), (100.0, 0.0)],
            ),
            (
                "curvedConnector2",
                json!([
                    {"type": "move", "x": 0, "y": 0},
                    {"type": "cubic", "cp1x": 50, "cp1y": 0, "cp2x": 100, "cp2y": 40,
                        "x": 100, "y": 80}
                ]),
                [(0.0, 0.0), (50.0, 0.0), (100.0, 40.0), (100.0, 80.0)],
            ),
        ] {
            let commands: Vec<ShapePathCommand> = serde_json::from_value(commands).unwrap();
            assert_eq!(
                path_endpoints(&commands).unwrap(),
                Some(expected),
                "{preset}"
            );
        }
    }

    fn picture_scene(references: &[&str]) -> DisplayList {
        let primitives: Vec<Value> = references
            .iter()
            .enumerate()
            .map(|(index, reference)| {
                json!({
                    "kind": "image",
                    "relId": reference,
                    "x": 2 + index * 16,
                    "y": 2,
                    "w": 12,
                    "h": 12
                })
            })
            .collect();
        serde_json::from_value(json!({
            "pages": [{
                "pageIndex": 0,
                "width": references.len() * 16 + 4,
                "height": 20,
                "primitives": primitives
            }]
        }))
        .expect("display list")
    }

    fn render_pictures(
        scene: &DisplayList,
        images: &ImageMap,
        cache: &mut ImageCache,
        scale: f32,
    ) -> RenderedPage {
        let fonts = FontStore::new();
        let chains = FontChains::new();
        let resources = RenderResources::new(&fonts, &chains, images);
        render_page_cached_scaled(
            scene,
            0,
            &resources,
            &mut GlyphCache::default(),
            cache,
            scale,
        )
        .expect("render")
    }

    fn picture_pixel(bytes: &[u8], x: u32, y: u32) -> [u8; 4] {
        let pixels = image::load_from_memory(bytes).expect("png").into_rgba8();
        pixels.get_pixel(x, y).0
    }

    #[test]
    fn a_rotated_and_flipped_frame_keeps_a_closed_placeholder_border() {
        let scene: DisplayList = serde_json::from_value(json!({
            "pages": [{
                "pageIndex": 0,
                "width": 40,
                "height": 40,
                "primitives": [{
                    "kind": "image",
                    "relId": "rIdMissing",
                    "x": 10,
                    "y": 15,
                    "w": 20,
                    "h": 10,
                    "rotationDeg": 90,
                    "flipH": true
                }]
            }]
        }))
        .expect("display list");
        for scale in [1u32, 2] {
            let rendered = render_pictures(
                &scene,
                &ImageMap::new(),
                &mut ImageCache::default(),
                scale as f32,
            );
            assert_eq!(rendered.skipped_pictures.len(), 1);
            let at = |x: u32, y: u32| picture_pixel(&rendered.bytes, x * scale, y * scale);
            assert_eq!(at(20, 20), PLACEHOLDER_FILL);
            for (x, y) in [(15, 20), (24, 20), (20, 10), (20, 29), (15, 10), (24, 29)] {
                assert_eq!(
                    at(x, y),
                    PLACEHOLDER_BORDER,
                    "border at {x},{y} scale {scale}"
                );
            }
            for (x, y) in [(14, 20), (25, 20), (20, 9), (20, 30)] {
                assert_eq!(
                    at(x, y),
                    [255, 255, 255, 255],
                    "outside at {x},{y} scale {scale}"
                );
            }
        }
    }

    #[test]
    fn a_picture_with_no_source_is_reported_by_its_relationship_id() {
        let picture = |relationship_id: Option<&str>, x: u32| {
            let mut image = json!({
                "kind": "image",
                "relId": "",
                "x": x,
                "y": 2,
                "w": 12,
                "h": 12
            });
            if let Some(id) = relationship_id {
                image["relationshipId"] = json!(id);
            }
            image
        };
        let scene: DisplayList = serde_json::from_value(json!({
            "pages": [{
                "pageIndex": 0,
                "width": 36,
                "height": 20,
                "primitives": [picture(Some("rIdLost"), 2), picture(None, 18)]
            }]
        }))
        .expect("display list");
        let rendered = render_pictures(&scene, &ImageMap::new(), &mut ImageCache::default(), 1.0);
        let named: Vec<(&str, PictureReason)> = rendered
            .skipped_pictures
            .iter()
            .map(|picture| (picture.id.as_str(), picture.reason))
            .collect();
        let expected = vec![
            ("rIdLost", PictureReason::Missing),
            ("", PictureReason::Missing),
        ];
        assert_eq!(
            named, expected,
            "only a picture with a relationship id is named"
        );
        assert_eq!(
            picture_pixel(&rendered.bytes, 8, 8),
            PLACEHOLDER_FILL,
            "a named missing picture still draws its placeholder",
        );
    }

    #[test]
    fn a_failed_picture_is_reported_at_its_position_beside_one_with_the_same_id() {
        let drawn = "data:image/png;base64,iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAYAAAAfFcSJAAAADUlEQVR4nGNgYPj/HwADAgH/5ncLrgAAAABJRU5ErkJggg==";
        let failed = "data:image/png;base64,bm90IGFuIGltYWdl";
        let scene = picture_scene(&[drawn, failed]);
        let rendered = render_pictures(&scene, &ImageMap::new(), &mut ImageCache::default(), 1.0);
        let reported: Vec<(&str, PrimitiveAt)> = rendered
            .skipped_pictures
            .iter()
            .map(|picture| (picture.id.as_str(), picture.at))
            .collect();
        let at = PrimitiveAt {
            region: Region::Body,
            index: 1,
        };
        assert_eq!(reported, [("data:image/png;base64", at)]);
    }

    #[test]
    fn missing_and_unknown_pictures_paint_scaled_placeholders_and_report_reasons() {
        let scene = picture_scene(&["rIdMissing", "rIdGarbage"]);
        let images = ImageMap::from([("rIdGarbage".to_owned(), b"not an image".to_vec())]);
        let mut cache = ImageCache::default();
        for scale in [1, 2] {
            let rendered = render_pictures(&scene, &images, &mut cache, scale as f32);
            assert_eq!(rendered.skipped_images, 2);
            assert_eq!(rendered.skipped_images, rendered.skipped_pictures.len());
            assert_eq!(
                rendered.skipped_pictures,
                vec![
                    SkippedPicture {
                        id: "rIdMissing".to_owned(),
                        reason: PictureReason::Missing,
                        limit: None,
                        actual: None,
                        unit: None,
                        at: PrimitiveAt {
                            region: Region::Body,
                            index: 0,
                        },
                    },
                    SkippedPicture {
                        id: "rIdGarbage".to_owned(),
                        reason: PictureReason::Unsupported,
                        limit: None,
                        actual: None,
                        unit: None,
                        at: PrimitiveAt {
                            region: Region::Body,
                            index: 1,
                        },
                    },
                ],
            );
            for x in [2, 18] {
                assert_eq!(
                    picture_pixel(&rendered.bytes, (x + 6) * scale, 8 * scale),
                    PLACEHOLDER_FILL,
                );
                assert_eq!(
                    picture_pixel(&rendered.bytes, x * scale, 8 * scale),
                    PLACEHOLDER_BORDER,
                );
                assert_eq!(
                    picture_pixel(&rendered.bytes, (x - 1) * scale, 8 * scale),
                    [255, 255, 255, 255],
                );
            }
        }
    }

    #[test]
    fn a_missing_picture_fill_paints_a_placeholder_instead_of_its_solid_fill() {
        for paint in [
            json!({"kind": "picture", "pictureRelId": "rIdMissing"}),
            json!({"kind": "picture"}),
        ] {
            let id = paint
                .get("pictureRelId")
                .and_then(Value::as_str)
                .unwrap_or_default()
                .to_owned();
            let scene: DisplayList = serde_json::from_value(json!({
                "pages": [{
                    "pageIndex": 0,
                    "width": 20,
                    "height": 20,
                    "primitives": [{
                        "kind": "shape",
                        "x": 2,
                        "y": 2,
                        "w": 12,
                        "h": 12,
                        "geometryPath": [
                            {"type": "move", "x": 2, "y": 2},
                            {"type": "line", "x": 14, "y": 2},
                            {"type": "line", "x": 14, "y": 14},
                            {"type": "line", "x": 2, "y": 14},
                            {"type": "close"}
                        ],
                        "fill": "#0000ff",
                        "fillPaint": paint,
                        "stroke": {"color": "#00ff00", "width": 2}
                    }]
                }]
            }))
            .expect("display list");
            let rendered =
                render_pictures(&scene, &ImageMap::new(), &mut ImageCache::default(), 1.0);
            assert_eq!(picture_pixel(&rendered.bytes, 8, 8), PLACEHOLDER_FILL);
            assert_eq!(picture_pixel(&rendered.bytes, 2, 8), [0, 255, 0, 255]);
            assert_eq!(rendered.skipped_images, 1);
            assert_eq!(rendered.skipped_pictures.len(), 1);
            let picture = &rendered.skipped_pictures[0];
            assert_eq!(picture.id, id);
            assert_eq!(picture.reason, PictureReason::Missing);
            assert_eq!(picture.limit, None);
            assert_eq!(picture.actual, None);
            assert_eq!(picture.unit, None);
        }
    }

    #[test]
    fn repeated_cached_refusals_keep_each_reference_and_hide_data_payloads() {
        let scene = picture_scene(&[
            "rIdFirst",
            "rIdSecond",
            "rIdFirst",
            "rIdBrokenPng",
            "data:image/png;base64,%%%%",
            "data:image/jpeg;base64,%%%%",
            "data:image/png,private-payload",
        ]);
        let images = ImageMap::from([
            ("rIdFirst".to_owned(), b"not an image".to_vec()),
            ("rIdSecond".to_owned(), b"not an image".to_vec()),
            ("rIdBrokenPng".to_owned(), b"\x89PNG\r\n\x1a\n".to_vec()),
        ]);
        let mut cache = ImageCache::default();
        let expected = [
            ("rIdFirst", PictureReason::Unsupported),
            ("rIdSecond", PictureReason::Unsupported),
            ("rIdFirst", PictureReason::Unsupported),
            ("rIdBrokenPng", PictureReason::DecodeFailed),
            ("data:image/png;base64", PictureReason::DecodeFailed),
            ("data:image/jpeg;base64", PictureReason::DecodeFailed),
            ("data:image/png", PictureReason::Missing),
        ];
        for _ in 0..2 {
            let rendered = render_pictures(&scene, &images, &mut cache, 1.0);
            assert_eq!(rendered.skipped_images, expected.len());
            assert_eq!(rendered.skipped_images, rendered.skipped_pictures.len());
            for (picture, (id, reason)) in rendered.skipped_pictures.iter().zip(expected) {
                assert_eq!(picture.id, id);
                assert_eq!(picture.reason, reason);
                assert_eq!(picture.limit, None);
                assert_eq!(picture.actual, None);
                assert_eq!(picture.unit, None);
            }
        }
    }

    #[test]
    fn an_oversized_picture_keeps_its_pixel_limit_and_actual_size_in_the_cache() {
        let bytes = base64::engine::general_purpose::STANDARD
            .decode(concat!(
                "iVBORw0KGgoAAAANSUhEUgAAnEAAAJxACAIAAADebplS",
                "AAAAC0lEQVR4nGNgQAUAABAAATm9j2UAAAAASUVORK5CYII=",
            ))
            .expect("png header");
        let images = ImageMap::from([
            ("rIdHuge".to_owned(), bytes.clone()),
            ("rIdHugeAgain".to_owned(), bytes),
        ]);
        let scene = picture_scene(&["rIdHuge", "rIdHugeAgain"]);
        let mut cache = ImageCache::default();
        for _ in 0..2 {
            let rendered = render_pictures(&scene, &images, &mut cache, 1.0);
            assert_eq!(rendered.skipped_images, 2);
            assert_eq!(rendered.skipped_pictures.len(), 2);
            for (picture, id) in rendered
                .skipped_pictures
                .iter()
                .zip(["rIdHuge", "rIdHugeAgain"])
            {
                assert_eq!(picture.id, id);
                assert_eq!(picture.reason, PictureReason::TooLarge);
                assert_eq!(picture.limit, Some(MAX_IMAGE_PIXELS));
                assert_eq!(picture.actual, Some(40_000 * 40_000));
                assert!(picture.actual > picture.limit);
                assert_eq!(picture.unit, Some("pixels"));
            }
        }
    }

    #[test]
    fn a_cached_picture_reports_the_page_total_it_would_have_reached() {
        let mut cache = ImageCache::default();
        let source = b"cached picture";
        let key = cache.key(&ImageSource::Registered(source));
        cache.insert(
            key,
            Ok(Arc::new(DecodedPicture {
                pixmap: Pixmap::new(1, 1).expect("picture"),
                intrinsic: None,
                quarter_turn: None,
            })),
            ImageCharge {
                pixels: 64,
                bytes_post: 256,
                ..ImageCharge::default()
            },
        );
        let mut page = PageImages::new(&mut cache);
        page.pixels = MAX_PAGE_IMAGE_PIXELS - 32;
        for id in ["rIdFirst", "rIdSecond"] {
            assert!(page.resolve(id, ImageSource::Registered(source)).is_none());
        }
        assert_eq!(page.skipped, page.pictures.len());
        assert_eq!(page.skipped, 2);
        for (picture, id) in page.pictures.iter().zip(["rIdFirst", "rIdSecond"]) {
            assert_eq!(picture.id, id);
            assert_eq!(picture.reason, PictureReason::Budget);
            assert_eq!(picture.limit, Some(MAX_PAGE_IMAGE_PIXELS));
            assert_eq!(picture.actual, Some(MAX_PAGE_IMAGE_PIXELS + 32));
            assert_eq!(picture.unit, Some("pixels"));
        }
        let mut next = PageImages::new(&mut cache);
        assert!(
            next.resolve("rIdFirst", ImageSource::Registered(source))
                .is_some()
        );
        assert!(next.pictures.is_empty());
    }

    #[test]
    fn the_parsers_metafile_stand_in_is_reported_as_a_metafile_placeholder() {
        let scene = picture_scene(&["rIdStandIn"]);
        let images = ImageMap::from([(
            "rIdStandIn".to_owned(),
            ooxml_metafile::placeholder_svg(96.0, 72.5).into_bytes(),
        )]);
        let rendered = render_pictures(&scene, &images, &mut ImageCache::default(), 1.0);
        assert_eq!(rendered.skipped_pictures.len(), 1);
        assert_eq!(rendered.skipped_pictures[0].reason, PictureReason::Metafile);
    }

    #[test]
    fn a_cached_refusal_keeps_its_reason_on_a_page_without_budget_left() {
        let mut cache = ImageCache::default();
        let broken = b"cached refusal";
        let key = cache.key(&ImageSource::Registered(broken));
        cache.insert(
            key,
            Err(PictureFailure::new(PictureReason::DecodeFailed)),
            ImageCharge {
                bytes_pre: 256,
                ..ImageCharge::default()
            },
        );
        let mut page = PageImages::new(&mut cache);
        page.bytes = MAX_PAGE_IMAGE_BYTES - 1;
        assert!(
            page.resolve("rIdBroken", ImageSource::Registered(broken))
                .is_none()
        );
        assert_eq!(page.pictures.len(), 1);
        assert_eq!(page.pictures[0].reason, PictureReason::DecodeFailed);
        assert_eq!(page.pictures[0].limit, None);
        assert!(page.refusal.is_none());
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
    fn a_tiff_whose_decode_its_size_does_not_bound_is_refused_before_opening() {
        assert_eq!(decoded_size(&rgb_tiff(1)), Some((2, 1)));
        let tiff = jpeg_tiff();
        assert!(opens_without_the_check(&tiff));
        assert_eq!(decoded_size(&tiff), None);
    }

    fn decoded_size(bytes: &[u8]) -> Option<(u32, u32)> {
        let mut cache = ImageCache::default();
        let mut page = PageImages::new(&mut cache);
        match page.decode(bytes, &mut ImageCharge::default()) {
            Decode::Decoded(pixmap) => Some((pixmap.width(), pixmap.height())),
            _ => None,
        }
    }

    fn solid_rgb_png(width: u32, height: u32) -> Vec<u8> {
        let mut bytes = Vec::new();
        {
            let mut encoder = png::Encoder::new(&mut bytes, width, height);
            encoder.set_color(png::ColorType::Rgb);
            encoder.set_compression(png::Compression::Fast);
            let mut writer = encoder.write_header().expect("png header");
            let mut stream = writer.stream_writer().expect("png stream");
            let row = [0x11_u8, 0x66, 0xcc].repeat(width as usize);
            for _ in 0..height {
                std::io::Write::write_all(&mut stream, &row).expect("png row");
            }
            stream.finish().expect("png finish");
        }
        bytes
    }

    #[test]
    fn only_a_picture_past_the_pixel_cap_is_decoded_reduced() {
        let mut jpeg = Vec::new();
        image::codecs::jpeg::JpegEncoder::new(&mut jpeg)
            .encode_image(&image::RgbImage::from_pixel(
                5000,
                1000,
                image::Rgb([200, 40, 10]),
            ))
            .expect("jpeg");
        assert_eq!(decoded_size(&jpeg), Some((5000, 1000)));
        assert_eq!(decoded_size(&solid_rgb_png(6000, 6000)), Some((4096, 4096)));
    }

    #[test]
    fn a_full_page_shows_a_photo_smaller_and_leaves_the_next_page_the_whole_one() {
        let png = solid_rgb_png(3000, 2000);
        let inline = base64::engine::general_purpose::STANDARD.encode(&png);
        for registered in [true, false] {
            let source = || match registered {
                true => ImageSource::Registered(&png),
                false => ImageSource::Data(&inline),
            };
            let mut cache = ImageCache::default();
            let mut grid = None;
            for (pixels, size) in [
                (MAX_PAGE_IMAGE_PIXELS - 5_999_999, (2443, 1629)),
                (MAX_PAGE_IMAGE_PIXELS - 6_000_000, (3000, 2000)),
                (MAX_PAGE_IMAGE_PIXELS - 5_999_999, (2443, 1629)),
            ] {
                let mut page = PageImages::new(&mut cache);
                page.pixels = pixels;
                let photo = page.resolve("rIdPhoto", source()).expect("photo");
                assert_eq!((photo.width(), photo.height()), size);
                let paint = json!({ "pictureTile": { "scaleX": 0.1, "scaleY": 0.1 } });
                let tiles =
                    picture_tiles(&paint, &photo, photo.intrinsic, 0.0, 0.0, 900.0, 600.0).unwrap();
                let places: Vec<_> = tiles.iter().map(|tile| (tile.tx, tile.ty)).collect();
                assert_eq!(places[1], (300.0, 0.0));
                assert_eq!(places, *grid.get_or_insert_with(|| places.clone()));
                assert!(page.pictures.is_empty() && page.refusal.is_none());
                assert_eq!(page.reduced, if size.0 == 3000 { 0 } else { 6_000_000 });
            }
            let mut page = PageImages::new(&mut cache);
            page.pixels = MAX_PAGE_IMAGE_PIXELS;
            page.reduced = MAX_PAGE_REDUCED_PIXELS;
            assert!(page.resolve("rIdPhoto", source()).is_none());
            assert_eq!(page.pictures[0].reason, PictureReason::Budget);
            assert_eq!(page.pictures[0].limit, Some(MAX_PAGE_REDUCED_PIXELS));
        }
    }

    #[test]
    fn a_photo_past_the_pixel_cap_fits_a_page_with_little_room() {
        let huge = solid_rgb_png(6000, 6000);
        let mut cache = ImageCache::default();
        for left in [4096 * 4096 * 4 - 1, 4096 * 4096 * 4, 4096 * 4096 * 4 - 1] {
            let mut page = PageImages::new(&mut cache);
            page.bytes = MAX_PAGE_IMAGE_BYTES - left;
            let photo = page
                .resolve("rIdHuge", ImageSource::Registered(&huge))
                .expect("photo");
            assert_eq!(photo.width() == 4096, left == 4096 * 4096 * 4);
            assert_eq!(photo.intrinsic, Some((6000.0, 6000.0)));
        }
    }

    #[test]
    fn a_photo_past_the_pixel_cap_takes_no_pixels_from_the_others() {
        let huge = solid_rgb_png(6000, 6000);
        let mut cache = ImageCache::default();
        for _ in 0..2 {
            let mut page = PageImages::new(&mut cache);
            page.pixels = MAX_PAGE_IMAGE_PIXELS;
            assert!(
                page.resolve("rIdHuge", ImageSource::Registered(&huge))
                    .is_some()
            );
            assert_eq!(page.reduced, 36_000_000);
            assert_eq!(page.bytes, 4096 * 4096 * 4);
        }
    }

    fn clip(x: f32, y: f32, w: f32, h: f32) -> FRect {
        FRect { x, y, w, h }
    }

    /// Every clipped primitive clears its surface and blits it whole, so a
    /// surface grown to a running maximum makes one page-sized clip charge
    /// every small clip after it for the whole page.
    #[test]
    fn a_clip_surface_shrinks_back_to_the_clip_it_serves() {
        let mut pixmap = Pixmap::new(800, 1120).expect("page");
        let mut glyphs = GlyphCache::default();
        let mut images = ImageCache::default();
        let mut renderer = Renderer::new(800, 1120, &mut glyphs, &mut images);
        let mut surface = ClipSurface::default();
        for rect in [clip(0.0, 0.0, 800.0, 1120.0), clip(8.0, 8.0, 64.0, 16.0)] {
            surface
                .paint(
                    &mut pixmap,
                    rect,
                    &mut renderer.scratch,
                    |_, _, _, _| Ok(()),
                )
                .expect("clipped paint");
        }
        assert_eq!(surface.size, (64, 16));
    }

    /// The surface is one reused allocation, so a page that keeps resizing it
    /// is charged its high-water mark rather than every resize.
    #[test]
    fn a_resized_clip_surface_is_charged_once_at_its_high_water_mark() {
        let mut pixmap = Pixmap::new(400, 560).expect("page");
        let mut glyphs = GlyphCache::default();
        let mut images = ImageCache::default();
        let mut renderer = Renderer::new(400, 560, &mut glyphs, &mut images);
        let mut surface = ClipSurface::default();
        for index in 0..32 {
            let rect = if index % 2 == 0 {
                clip(0.0, 0.0, 400.0, 560.0)
            } else {
                clip(8.0, index as f32, 64.0, 16.0)
            };
            surface
                .paint(
                    &mut pixmap,
                    rect,
                    &mut renderer.scratch,
                    |_, _, _, _| Ok(()),
                )
                .expect("clipped paint");
        }
        assert_eq!(
            renderer.scratch.budget.scratch,
            400 * 560 * CLIP_BYTES_PER_PIXEL
        );
    }

    fn half_black(target: &mut Pixmap, x: f32, transform: Transform, mask: Option<&Mask>) {
        let mut paint = Paint::default();
        paint.set_color_rgba8(0, 0, 0, 128);
        let rect = Rect::from_xywh(x, 2.0, 6.0, 6.0).expect("rect");
        target.fill_rect(rect, &paint, transform, mask);
    }

    #[test]
    fn a_shared_clip_composites_each_primitive_once() {
        let mut glyphs = GlyphCache::default();
        let mut images = ImageCache::default();
        let mut renderer = Renderer::new(40, 20, &mut glyphs, &mut images);
        let mut alone = Pixmap::new(40, 20).expect("page");
        alone.fill(Color::WHITE);
        let mut pixmap = alone.clone();
        let mut surface = ClipSurface::default();
        surface
            .paint(
                &mut alone,
                clip(0.0, 0.0, 40.0, 20.0),
                &mut renderer.scratch,
                |t, _, tr, m| {
                    half_black(t, 2.0, tr, m);
                    Ok(())
                },
            )
            .expect("clipped paint");
        let mut surface = ClipSurface::default();
        for x in [2.0, 20.0, 30.0] {
            surface
                .paint(
                    &mut pixmap,
                    clip(0.0, 0.0, 40.0, 20.0),
                    &mut renderer.scratch,
                    |t, _, tr, m| {
                        half_black(t, x, tr, m);
                        Ok(())
                    },
                )
                .expect("clipped paint");
        }
        assert!(alone.pixel(4, 4).unwrap().red() < 255);
        for x in [4, 22, 32] {
            assert_eq!(pixmap.pixel(x, 4), alone.pixel(4, 4), "at {x}");
        }
    }

    #[test]
    fn a_failed_clipped_paint_leaves_no_residue_for_the_next() {
        let mut glyphs = GlyphCache::default();
        let mut images = ImageCache::default();
        let mut renderer = Renderer::new(40, 20, &mut glyphs, &mut images);
        let mut pixmap = Pixmap::new(40, 20).expect("page");
        pixmap.fill(Color::WHITE);
        let mut surface = ClipSurface::default();
        let failed = surface.paint(
            &mut pixmap,
            clip(0.0, 0.0, 40.0, 20.0),
            &mut renderer.scratch,
            |t, _, tr, m| {
                half_black(t, 2.0, tr, m);
                Err("refused".to_string())
            },
        );
        assert!(failed.is_err());
        surface
            .paint(
                &mut pixmap,
                clip(0.0, 0.0, 40.0, 20.0),
                &mut renderer.scratch,
                |_, _, _, _| Ok(()),
            )
            .expect("clipped paint");
        assert_eq!(pixmap.pixel(4, 4).unwrap().red(), 255);
    }

    /// One entry past the byte budget evicts the least recently resolved
    /// entries, oldest stamp first, not every entry or the newest one.
    #[test]
    fn the_cache_evicts_least_recently_resolved_first() {
        let mut cache = ImageCache::new();
        let put = |cache: &mut ImageCache, key: u64, weight: u64| {
            cache.clock += 1;
            cache.entries.insert(
                key,
                CachedImage {
                    outcome: None,
                    refusal: Some(PictureFailure::new(PictureReason::Unsupported)),
                    charge: ImageCharge::default(),
                    weight,
                    stamp: cache.clock,
                },
            );
            cache.recency.insert((cache.clock, key), ());
            cache.bytes += weight;
        };
        put(&mut cache, 1, MAX_IMAGE_CACHE_BYTES / 2);
        put(&mut cache, 2, MAX_IMAGE_CACHE_BYTES / 2);
        put(&mut cache, 3, 1);
        let _ = cache.get(1).expect("key 1 still cached");
        put(&mut cache, 4, MAX_IMAGE_CACHE_BYTES / 2);
        // `put` bypasses `insert`, so drive the same eviction loop by hand.
        while cache.bytes > MAX_IMAGE_CACHE_BYTES {
            let (stamp, evicted) = *cache.recency.keys().next().expect("an entry");
            cache.recency.remove(&(stamp, evicted));
            cache.bytes -= cache.entries.remove(&evicted).expect("entry").weight;
        }
        assert!(cache.entries.contains_key(&1), "recently resolved");
        assert!(cache.entries.contains_key(&4), "newest");
        assert!(
            cache.entries.keys().all(|key| matches!(key, 1 | 4)),
            "evicted the oldest-resolved keys first: {:?}",
            cache.entries.keys().collect::<Vec<_>>()
        );
        assert!(cache.bytes <= MAX_IMAGE_CACHE_BYTES);
    }

    /// A page's budget is its own: replaying a cached decode spends exactly
    /// the charge the fresh decode recorded, in the same check order.
    #[test]
    fn a_replayed_charge_spends_exactly_what_the_decode_spent() {
        let mut cache = ImageCache::new();
        let mut page = PageImages::new(&mut cache);
        let charge = ImageCharge {
            bytes_pre: 100,
            pixels: 64,
            reduced: 32,
            bytes_post: 1_000,
            work: 10,
        };
        assert!(page.charge(charge));
        assert_eq!(page.bytes, 1_100);
        assert_eq!(page.pixels, 64);
        assert_eq!(page.reduced, 32);
        assert_eq!(page.work, 10);
        let mut broke = PageImages::new(&mut cache);
        broke.bytes = MAX_PAGE_IMAGE_BYTES;
        assert!(!broke.charge(charge));
        let failure = broke.refusal.expect("budget refusal");
        assert_eq!(failure.reason, PictureReason::Budget);
        assert_eq!(failure.limit, Some(MAX_PAGE_IMAGE_BYTES));
        assert_eq!(failure.actual, Some(MAX_PAGE_IMAGE_BYTES + 100));
        assert_eq!(failure.unit, Some("bytes"));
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
    fn a_gif_frame_past_its_screen_waits_for_a_page_with_budget_left() {
        let mut gif = gif_bytes(64, 64);
        gif[6..10].copy_from_slice(&[1, 0, 1, 0]);
        let mut cache = ImageCache::new();
        let mut crowded = PageImages::new(&mut cache);
        crowded.pixels = MAX_PAGE_IMAGE_PIXELS - 16;
        crowded.bytes = MAX_PAGE_IMAGE_BYTES - 1024;
        assert!(
            crowded
                .resolve("rIdGif", ImageSource::Registered(&gif))
                .is_none()
        );
        let pixmap = PageImages::new(&mut cache)
            .resolve("rIdGif", ImageSource::Registered(&gif))
            .expect("a page with budget left decodes it");
        assert_eq!((pixmap.width(), pixmap.height()), (1, 1));

        let gif = gif_bytes(64, 64);
        let mut cache = ImageCache::new();
        let mut page = PageImages::new(&mut cache);
        let mut charge = ImageCharge::default();
        assert!(matches!(page.decode(&gif, &mut charge), Decode::Decoded(_)));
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

    fn photo_page(orientation: u8, image: Value) -> Vec<u8> {
        let scene: DisplayList = serde_json::from_value(json!({
            "pages": [{"pageIndex": 0, "width": 200, "height": 200, "primitives": [image]}]
        }))
        .expect("display list");
        let images = ImageMap::from([("rId1".to_owned(), photo(orientation))]);
        render_pictures(&scene, &images, &mut ImageCache::default(), 1.0).bytes
    }

    #[test]
    fn a_photo_is_turned_by_its_box_and_not_by_its_camera_tag() {
        for (orientation, w, h, rotation, expected) in PHOTOS {
            let page = photo_page(
                orientation,
                json!({
                    "kind": "image", "relId": "rId1", "rotationDeg": rotation,
                    "x": 100 - w / 2, "y": 100 - h / 2, "w": w, "h": h
                }),
            );
            let (w, h) = if rotation % 180.0 == 0.0 {
                (w, h)
            } else {
                (h, w)
            };
            assert_eq!(
                quarters(&page, w, h),
                expected,
                "{orientation} {w}x{h} {rotation}"
            );
        }
    }

    #[test]
    fn a_photo_shown_upright_keeps_the_crop_of_its_box() {
        let page = photo_page(
            6,
            json!({
                "kind": "image", "relId": "rId1", "x": 70, "y": 70, "w": 60, "h": 60,
                "crop": {"left": 0, "top": 0.5, "right": 0, "bottom": 0}
            }),
        );
        assert_eq!(quarters(&page, 60, 60), "YGYG");
    }
}

#[cfg(test)]
mod shared_helper_tests {
    use super::*;

    #[test]
    fn color_keeps_css_forms_and_error_text() {
        assert_eq!(
            parse_color("rgba(1,2,3,0.5)"),
            Ok(Color::from_rgba8(1, 2, 3, 128))
        );
        assert_eq!(
            parse_color("#abcd"),
            Ok(Color::from_rgba8(170, 187, 204, 221))
        );
        assert_eq!(parse_color("Black"), Ok(Color::from_rgba8(0, 0, 0, 255)));
        assert_eq!(parse_color("ochre"), Err("bad color: ochre".to_string()));
    }
}
