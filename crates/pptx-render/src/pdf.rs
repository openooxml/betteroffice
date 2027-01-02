//! Vector PDF pages for laid-out slides.

use std::collections::{BTreeMap, HashMap, HashSet};
use std::sync::Arc;

use ooxml_drawingml::GeometryPathCommand;
use ooxml_drawingml::camera::QuarterTurn;
use ooxml_pdf::{
    Affine as PdfAffine, Cluster, Color, Dash, Document, FillRule, Font as PdfFont,
    FontId as PdfFontId, Glyph, GlyphRun, ImageData, ImageId, LineJoin, LinearGradient, LinkTarget,
    Op, OutlineItem, Page, Paint as PdfPaint, Path as PdfPath, PathSeg, Point, RadialGradient,
    Rect as PdfRect, Stroke as PdfStroke, TextMode,
};
use ooxml_text::embolden::EMBOLDEN_EM_PER_SIDE;
use ooxml_text::{BaseDirection, FontId, FontStore, SymbolFont, bidi_paragraphs};
use pptx_parse::{PptxPackage, ShapeClick};

use crate::display_list::{
    GradientType, Paint, PositionedTextLine, PositionedTextRun, Primitive, SurfaceDisplayList,
    TextLinkTarget, TextParagraph, Transform as SlideTransform,
};
use crate::{RenderError, RenderedSlide};

mod arrows;
mod pictures;
mod session;
#[doc(hidden)]
pub use ooxml_pdf::ImageSource;
#[doc(hidden)]
pub use pictures::SlidePictures;
pub use session::{PdfExport, PdfExportError, PdfOptions, export_session_pdf};

const PT: f32 = 72.0 / 96.0;
const BROWSER_FONT_ID: u32 = u32::MAX;
const MAX_PAGE_MEMORY: u64 = 1 << 30;

#[derive(Debug, Clone, PartialEq, Eq, Hash)]
pub struct PdfWarning {
    pub page: Option<u32>,
    pub kind: PdfWarningKind,
}

#[non_exhaustive]
#[derive(Debug, Clone, PartialEq, Eq, Hash)]
pub enum PdfWarningKind {
    /// A text shadow was dropped.
    TextShadowDropped,
    /// A visual effect was dropped.
    EffectDropped,
    /// A picture was rasterized.
    PictureRasterized,
    /// An image could not be decoded and was skipped.
    ImageUndecodable,
    /// A font was substituted.
    FontSubstituted,
    /// The font collection index was ignored.
    FontCollectionIndexIgnored,
    /// The font's variation coordinates were ignored.
    FontVariationIgnored,
    /// A font was embedded in full.
    FontEmbeddedWhole,
    /// A link used an unsupported scheme or action.
    LinkSchemeRejected,
    /// A referenced named destination was missing.
    DestinationMissing { name: String },
    /// Vertical text could not be written.
    VerticalTextUnsupported,
    /// A drawing operation could not be written.
    OpUnsupported,
    /// Text of a run could not be mapped.
    TextUnmapped,
    /// The slide's own file is unavailable, so its hidden state is unknown.
    VisibilityUnknown,
    /// Another recoverable issue was reported.
    Other,
}

/// Builds a warning for `page`.
pub fn warning(page: Option<u32>, kind: PdfWarningKind) -> PdfWarning {
    PdfWarning { page, kind }
}

/// The name the JS facade reports `kind` under.
pub fn pdf_warning_kind_name(kind: &PdfWarningKind) -> &'static str {
    match kind {
        PdfWarningKind::TextShadowDropped => "text_shadow_dropped",
        PdfWarningKind::EffectDropped => "effect_dropped",
        PdfWarningKind::PictureRasterized => "picture_rasterized",
        PdfWarningKind::ImageUndecodable => "image_undecodable",
        PdfWarningKind::FontSubstituted => "font_substituted",
        PdfWarningKind::FontCollectionIndexIgnored => "font_collection_index_ignored",
        PdfWarningKind::FontVariationIgnored => "font_variation_ignored",
        PdfWarningKind::FontEmbeddedWhole => "font_embedded_whole",
        PdfWarningKind::LinkSchemeRejected => "link_scheme_rejected",
        PdfWarningKind::DestinationMissing { .. } => "destination_missing",
        PdfWarningKind::VerticalTextUnsupported => "vertical_text_unsupported",
        PdfWarningKind::OpUnsupported => "op_unsupported",
        PdfWarningKind::TextUnmapped => "text_unmapped",
        PdfWarningKind::VisibilityUnknown => "visibility_unknown",
        PdfWarningKind::Other => "other",
    }
}

impl PdfWarningKind {
    /// Translates a warning reported by the writer.
    pub fn from_writer(kind: ooxml_pdf::WarningKind) -> Self {
        use ooxml_pdf::WarningKind;
        match kind {
            WarningKind::FontCollectionIndexIgnored { .. } => Self::FontCollectionIndexIgnored,
            WarningKind::FontVariationIgnored { .. } => Self::FontVariationIgnored,
            WarningKind::ImageUndecodable { .. } => Self::ImageUndecodable,
            WarningKind::LinkSchemeRejected => Self::LinkSchemeRejected,
            WarningKind::DestinationMissing { name } => Self::DestinationMissing { name },
            WarningKind::FontEmbeddedWhole { .. } => Self::FontEmbeddedWhole,
            WarningKind::VerticalTextUnsupported => Self::VerticalTextUnsupported,
            WarningKind::OpUnsupported => Self::OpUnsupported,
            _ => Self::Other,
        }
    }
}

/// One laid-out slide to append to a [`PdfBuilder`].
pub struct PdfSlide<'a> {
    /// The slide's layout.
    pub list: &'a SurfaceDisplayList,
    /// The font store the slide was shaped with.
    pub fonts: &'a FontStore,
    /// The bytes of a media asset a picture on the slide references.
    pub media: &'a dyn Fn(&str) -> Option<Vec<u8>>,
    /// Zero-based index of the slide in the deck; names this page's destination `slide-<index>`.
    pub index: u32,
    /// Names the destination a slide or navigation link refers to, or `None` when the slides it
    /// points at are not part of the document.
    pub destination: &'a dyn Fn(&TextLinkTarget) -> Option<String>,
}

/// Fonts are cached per store and outline revision: a `FontId` means nothing outside the store
/// that issued it.
type FontKey = (u64, u64, u32);

/// Turns slides of one deck into pages of one PDF document. Pictures are known by their asset name
/// in that deck.
pub struct PdfBuilder {
    document: Document,
    fonts: HashMap<FontKey, Option<PdfFontId>>,
    images: HashMap<String, Option<ImageId>>,
    pictures: pictures::Pictures,
    warnings: Vec<PdfWarning>,
    seen_warnings: HashSet<PdfWarning>,
    page_memory: u64,
    max_page_memory: u64,
}

impl PdfBuilder {
    pub fn new() -> Self {
        Self {
            document: Document {
                pages: Vec::new(),
                fonts: Vec::new(),
                images: Vec::new(),
                ..Default::default()
            },
            fonts: HashMap::new(),
            images: HashMap::new(),
            pictures: pictures::Pictures::default(),
            warnings: Vec::new(),
            seen_warnings: HashSet::new(),
            page_memory: 0,
            max_page_memory: MAX_PAGE_MEMORY,
        }
    }

    pub fn document_mut(&mut self) -> &mut Document {
        &mut self.document
    }

    /// Pages added so far; the index the next slide gets.
    pub fn page_count(&self) -> usize {
        self.document.pages.len()
    }

    pub fn warnings(&self) -> &[PdfWarning] {
        &self.warnings
    }

    /// Records a warning once, whether the caller or the painter observed it.
    pub fn add_warning(&mut self, warning: PdfWarning) {
        if self.seen_warnings.insert(warning.clone()) {
            self.page_memory += 2 * size_of::<PdfWarning>() as u64;
            if let PdfWarningKind::DestinationMissing { name } = &warning.kind {
                self.page_memory += (name.capacity() + name.len()) as u64;
            }
            self.warnings.push(warning);
        }
    }

    pub fn finish(self) -> (Document, Vec<PdfWarning>) {
        (self.document, self.warnings)
    }

    /// Appends `slide` as the document's next page.
    pub fn add_slide(&mut self, slide: PdfSlide<'_>) -> Result<(), RenderError> {
        self.add_slide_with_pictures(slide, None, None)
    }

    #[doc(hidden)]
    pub fn add_slide_with_pictures<'a>(
        &'a mut self,
        slide: PdfSlide<'a>,
        pictures: Option<&'a mut dyn SlidePictures>,
        assets: Option<&'a HashMap<&'a str, &'a [u8]>>,
    ) -> Result<(), RenderError> {
        let title = slide_title(slide.list);
        self.paint_slide(slide, title, &[], pictures, assets)
    }

    /// Appends `slide`, the display list of `rendered`, with the links of its whole shapes.
    #[doc(hidden)]
    pub fn add_rendered_slide<'a>(
        &'a mut self,
        rendered: &RenderedSlide,
        deck: &mut DeckLinks<'_>,
        slide: PdfSlide<'a>,
        pictures: Option<&'a mut dyn SlidePictures>,
        assets: Option<&'a HashMap<&'a str, &'a [u8]>>,
    ) -> Result<(), RenderError> {
        let links = rendered.shape_links(deck);
        self.paint_slide(slide, rendered.title.clone(), &links, pictures, assets)
    }

    fn paint_slide<'a>(
        &'a mut self,
        slide: PdfSlide<'a>,
        title: Option<String>,
        shape_links: &[ShapeLink],
        mut pictures: Option<&'a mut dyn SlidePictures>,
        assets: Option<&'a HashMap<&'a str, &'a [u8]>>,
    ) -> Result<(), RenderError> {
        let PdfSlide {
            list,
            fonts,
            media,
            index,
            destination,
        } = slide;
        let page = self.document.pages.len() as u32;
        let width = if list.width.is_finite() && list.width > 0.0 {
            list.width * PT
        } else {
            return Err(RenderError::ResourceLimit(
                "slide width is not finite".into(),
            ));
        };
        let height = if list.height.is_finite() && list.height > 0.0 {
            list.height * PT
        } else {
            return Err(RenderError::ResourceLimit(
                "slide height is not finite".into(),
            ));
        };
        let bounds = [0.0, 0.0, list.width, list.height];
        if let Some(pictures) = &mut pictures {
            pictures.begin_slide(list.width, list.height);
        }
        let mut paint = SlidePaint {
            builder: self,
            fonts,
            media,
            pictures,
            assets,
            page,
            slide_size: [list.width, list.height],
            destination,
            ops: Vec::new(),
            memory: OpMemory::default(),
            reading_index: 0,
        };
        let bookmark = OutlineItem {
            title: title.unwrap_or_else(|| format!("Slide {}", u64::from(index) + 1)),
            dest: format!("slide-{index}"),
            children: Vec::new(),
        };
        paint.memory.payload += bookmark_memory(&bookmark);
        paint.ops.push(Op::Dest {
            name: bookmark.dest.clone(),
            point: Point { x: 0.0, y: 0.0 },
        });
        paint.fill_rect_px(0.0, 0.0, width, height, WHITE);
        if let Some(background) = &list.background
            && let Some(kind) = paint.paint_of(background, bounds)
        {
            let path = rect_path(bounds);
            paint.ops.push(Op::FillPath {
                path,
                rule: FillRule::NonZero,
                paint: kind,
            });
        }
        for link in shape_links {
            paint.shape_link(link);
        }
        paint.check_memory()?;
        for primitive in &list.primitives {
            paint.primitive(primitive, None)?;
        }
        paint.builder.page_memory += paint.page_memory();
        let SlidePaint { builder, ops, .. } = paint;
        builder.document.outline.push(bookmark);
        builder.document.pages.push(Page {
            width,
            height,
            label: None,
            ops,
            artifacts: Vec::new(),
        });
        Ok(())
    }
}

impl Default for PdfBuilder {
    fn default() -> Self {
        Self::new()
    }
}

/// The title as the slide shows it, for a display list alone.
fn slide_title(list: &SurfaceDisplayList) -> Option<String> {
    let id = list.title_shape.as_ref()?;
    list.primitives
        .iter()
        .find_map(|primitive| match primitive {
            Primitive::TextBox {
                shape_id: Some(shape),
                paragraphs,
                ..
            } if shape == id => bookmark_text(paragraphs.iter().map(|paragraph| {
                let runs = paragraph.runs.iter();
                runs.map(|run| (None, run.text.as_str()))
            })),
            _ => None,
        })
}

pub(crate) const BOOKMARK_CHARS: usize = 1000;

/// The title of a bookmark from the runs of its paragraphs, each with its symbol font: blanks
/// joined, none at either end, and no run read behind the last character.
pub(crate) fn bookmark_text<'a, R>(paragraphs: impl Iterator<Item = R>) -> Option<String>
where
    R: Iterator<Item = (Option<SymbolFont>, &'a str)>,
{
    let (mut title, mut chars) = (String::new(), 0);
    let mut push = |text: &str| {
        for ch in text.chars() {
            if chars == BOOKMARK_CHARS {
                break;
            }
            let blank = ch.is_whitespace();
            if !blank || !title.is_empty() && !title.ends_with(' ') {
                title.push(if blank { ' ' } else { ch });
                chars += 1;
            }
        }
        chars < BOOKMARK_CHARS
    };
    'title: for runs in paragraphs {
        for (symbols, mut rest) in runs {
            while !rest.is_empty() {
                let end = rest.char_indices().nth(BOOKMARK_CHARS);
                let (part, behind) = rest.split_at(end.map_or(rest.len(), |(at, _)| at));
                let shown = symbols.and_then(|font| font.export_text(part));
                if !push(shown.as_ref().map_or(part, |shown| &shown.text)) {
                    break 'title;
                }
                rest = behind;
            }
        }
        if !push(" ") {
            break;
        }
    }
    if title.ends_with(' ') {
        title.pop();
    }
    (!title.is_empty()).then_some(title)
}

fn bookmark_memory(item: &OutlineItem) -> u64 {
    (size_of::<OutlineItem>() + item.title.capacity() + item.dest.capacity()) as u64
}

fn buffer_memory<T>(values: &Vec<T>) -> u64 {
    values.capacity() as u64 * size_of::<T>() as u64
}

fn paint_memory(paint: &PdfPaint) -> u64 {
    match paint {
        PdfPaint::Linear(gradient) => buffer_memory(&gradient.stops),
        PdfPaint::Radial(gradient) => buffer_memory(&gradient.stops),
        _ => 0,
    }
}

fn stroke_memory(stroke: &PdfStroke) -> u64 {
    stroke
        .dash
        .as_ref()
        .map_or(0, |dash| buffer_memory(&dash.array))
}

#[derive(Clone, Copy, Default)]
struct OpMemory {
    counted: usize,
    payload: u64,
}

fn ops_memory(ops: &[Op]) -> u64 {
    let mut bytes = 0;
    for op in ops {
        bytes += match op {
            Op::Clip { path, .. } => buffer_memory(&path.0),
            Op::FillPath { path, paint, .. } => buffer_memory(&path.0) + paint_memory(paint),
            Op::StrokePath {
                path,
                stroke,
                paint,
            } => buffer_memory(&path.0) + paint_memory(paint) + stroke_memory(stroke),
            Op::Image { alt, .. } => alt.as_ref().map_or(0, String::capacity) as u64,
            Op::GlyphRun(run) => {
                buffer_memory(&run.glyphs)
                    + buffer_memory(&run.clusters)
                    + run.text.capacity() as u64
                    + paint_memory(&run.paint)
                    + match &run.mode {
                        TextMode::Stroke(stroke) | TextMode::FillStroke(stroke) => {
                            stroke_memory(stroke)
                        }
                        _ => 0,
                    }
            }
            Op::Group { ops, .. } => buffer_memory(ops) + ops_memory(ops),
            Op::Link { rects, target } => {
                buffer_memory(rects)
                    + match target {
                        LinkTarget::Uri(name) | LinkTarget::Dest(name) => name.capacity() as u64,
                        _ => 0,
                    }
            }
            Op::Dest { name, .. } => name.capacity() as u64,
            _ => 0,
        };
    }
    bytes
}

const WHITE: Color = Color {
    r: 255,
    g: 255,
    b: 255,
    a: 255,
};

struct SlidePaint<'a> {
    builder: &'a mut PdfBuilder,
    fonts: &'a FontStore,
    media: &'a dyn Fn(&str) -> Option<Vec<u8>>,
    pictures: Option<&'a mut dyn SlidePictures>,
    assets: Option<&'a HashMap<&'a str, &'a [u8]>>,
    page: u32,
    slide_size: [f32; 2],
    destination: &'a dyn Fn(&TextLinkTarget) -> Option<String>,
    ops: Vec<Op>,
    memory: OpMemory,
    reading_index: u32,
}

impl SlidePaint<'_> {
    fn page_memory(&self) -> u64 {
        size_of::<Page>() as u64 + buffer_memory(&self.ops) + self.memory.payload
    }

    fn check_memory(&mut self) -> Result<(), RenderError> {
        self.memory.payload += ops_memory(&self.ops[self.memory.counted..]);
        self.memory.counted = self.ops.len();
        if self.builder.page_memory + self.page_memory() > self.builder.max_page_memory {
            return Err(RenderError::ResourceLimit(format!(
                "PDF pages exceed {} bytes",
                self.builder.max_page_memory
            )));
        }
        Ok(())
    }

    fn warn(&mut self, kind: PdfWarningKind) {
        self.builder.add_warning(warning(Some(self.page), kind));
    }

    fn fill_rect_px(&mut self, x: f32, y: f32, width: f32, height: f32, color: Color) {
        let path = rect_path([x / PT, y / PT, width / PT, height / PT]);
        self.ops.push(Op::FillPath {
            path,
            rule: FillRule::NonZero,
            paint: PdfPaint::Solid(color),
        });
    }

    fn pdf_font(&mut self, id: FontId) -> Option<PdfFontId> {
        let key = (self.fonts.id(), self.fonts.outline_revision(), id.to_u32());
        if let Some(&entry) = self.builder.fonts.get(&key) {
            return entry;
        }
        let entry = self.fonts.font_bytes(id).ok().map(|bytes| {
            let fonts = &mut self.builder.document.fonts;
            let known = fonts.iter().position(|font| *font.data == *bytes);
            let index = known.unwrap_or_else(|| {
                fonts.push(PdfFont {
                    data: Arc::from(bytes),
                    index: 0,
                    coords: Vec::new(),
                });
                fonts.len() - 1
            });
            PdfFontId(index as u32)
        });
        self.builder.fonts.insert(key, entry);
        entry
    }

    fn pdf_image(&mut self, asset: &str) -> Option<ImageId> {
        if let Some(&entry) = self.builder.images.get(asset) {
            return entry;
        }
        let entry = (self.media)(asset).map(|bytes| {
            let id = ImageId(self.builder.document.images.len() as u32);
            if let Some(turn) = QuarterTurn::read(&bytes) {
                self.builder.pictures.quarter_turns.insert(id, turn);
            }
            self.builder.document.images.push(ImageData {
                source: ImageSource::Encoded(Arc::from(bytes)),
            });
            id
        });
        self.builder.images.insert(asset.to_owned(), entry);
        entry
    }

    fn paint_of(&mut self, paint: &Paint, bounds: [f32; 4]) -> Option<PdfPaint> {
        match paint {
            Paint::Solid { color } => match parse_color(color) {
                Some(color) => Some(PdfPaint::Solid(color)),
                None => {
                    self.warn(PdfWarningKind::Other);
                    None
                }
            },
            Paint::Gradient {
                gradient_type,
                angle_deg,
                stops,
            } => {
                if matches!(
                    gradient_type,
                    GradientType::Rectangular | GradientType::Path
                ) {
                    self.warn(PdfWarningKind::EffectDropped);
                }
                self.gradient(*gradient_type, *angle_deg, stops, bounds)
            }
        }
    }

    fn gradient(
        &mut self,
        kind: GradientType,
        angle_deg: Option<f32>,
        stops: &[crate::display_list::GradientStop],
        bounds: [f32; 4],
    ) -> Option<PdfPaint> {
        let [x, y, w, h] = bounds;
        let mut parsed: Vec<(f32, Color)> = stops
            .iter()
            .filter_map(|stop| Some((stop.position.clamp(0.0, 1.0), parse_color(&stop.color)?)))
            .collect();
        parsed.sort_by(|left, right| {
            left.0
                .partial_cmp(&right.0)
                .unwrap_or_else(|| left.0.total_cmp(&right.0))
        });
        let first = parsed.first().copied()?;
        if parsed.len() == 1 {
            return Some(PdfPaint::Solid(first.1));
        }
        let stops: Vec<ooxml_pdf::GradientStop> = parsed
            .into_iter()
            .map(|(offset, color)| ooxml_pdf::GradientStop { offset, color })
            .collect();
        let center_x = x + w / 2.0;
        let center_y = y + h / 2.0;
        let radius = w.hypot(h) / 2.0;
        match kind {
            GradientType::Linear => {
                let radians = angle_deg.unwrap_or(0.0).to_radians();
                Some(PdfPaint::Linear(LinearGradient {
                    start: Point {
                        x: (center_x - radians.cos() * radius) * PT,
                        y: (center_y - radians.sin() * radius) * PT,
                    },
                    end: Point {
                        x: (center_x + radians.cos() * radius) * PT,
                        y: (center_y + radians.sin() * radius) * PT,
                    },
                    stops,
                }))
            }
            GradientType::Radial | GradientType::Rectangular | GradientType::Path => {
                let center = Point {
                    x: center_x * PT,
                    y: center_y * PT,
                };
                Some(PdfPaint::Radial(RadialGradient {
                    start: center,
                    start_radius: 0.0,
                    end: center,
                    end_radius: radius * PT,
                    stops,
                }))
            }
        }
    }

    fn stroke_of(
        &mut self,
        stroke: &crate::display_list::Stroke,
        bounds: [f32; 4],
    ) -> Option<(PdfStroke, PdfPaint)> {
        if !stroke.width.is_finite() || stroke.width <= 0.0 {
            return None;
        }
        let paint = match &stroke.paint {
            Some(paint) => self.paint_of(paint, bounds)?,
            None => match parse_color(&stroke.color) {
                Some(color) => PdfPaint::Solid(color),
                None => {
                    self.warn(PdfWarningKind::Other);
                    return None;
                }
            },
        };
        let join = match stroke.join.as_deref() {
            Some("round") => LineJoin::Round,
            Some("bevel") => LineJoin::Bevel,
            _ => LineJoin::Miter,
        };
        let width = stroke.width * PT;
        let dash = dash_pattern(stroke).map(|units| Dash {
            array: units.iter().map(|unit| unit * PT).collect(),
            offset: 0.0,
        });
        Some((
            PdfStroke {
                width,
                cap: ooxml_pdf::LineCap::Butt,
                join,
                miter_limit: 10.0,
                dash,
            },
            paint,
        ))
    }

    fn primitive(
        &mut self,
        primitive: &Primitive,
        clip: Option<LinkBounds>,
    ) -> Result<(), RenderError> {
        self.placed_primitive(primitive, clip, pictures::IDENTITY)
    }

    fn placed_primitive(
        &mut self,
        primitive: &Primitive,
        mut clip: Option<LinkBounds>,
        mut placement: PdfAffine,
    ) -> Result<(), RenderError> {
        let affine = local_affine(primitive);
        self.ops.push(Op::PushState);
        if let Some(affine) = affine {
            placement = pictures::compose(placement, affine);
            self.ops.push(Op::Transform(affine));
            clip = clip.map(|bounds| bounds.local(affine));
        }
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
                shadow,
                clip: shape_clip,
                even_odd,
                ..
            } => {
                let bounds = [*x, *y, *w, *h];
                let Some(outline) = shape_path(path, bounds) else {
                    self.ops.push(Op::PopState);
                    return self.check_memory();
                };
                let rule = if *even_odd {
                    FillRule::EvenOdd
                } else {
                    FillRule::NonZero
                };
                let clipped = shape_clip
                    .as_deref()
                    .and_then(|clip| shape_path(clip, bounds));
                if let Some(clip) = &clipped {
                    self.ops.push(Op::PushState);
                    self.ops.push(Op::Clip {
                        path: clip.clone(),
                        rule,
                    });
                }
                if shadow.is_some() {
                    self.shadow(primitive, None, placement);
                }
                if let Some(fill) = fill
                    && let Some(paint) = self.paint_of(fill, bounds)
                {
                    self.ops.push(Op::FillPath {
                        path: outline.clone(),
                        rule,
                        paint,
                    });
                }
                if let Some(stroke) = stroke
                    && let Some((style, paint)) = self.stroke_of(stroke, bounds)
                {
                    let ends = crate::line_ends::line_ends(path, stroke, bounds);
                    let ink = (!ends.is_empty()).then(|| paint.clone());
                    self.ops.push(Op::StrokePath {
                        path: outline,
                        stroke: style,
                        paint,
                    });
                    if let Some(ink) = ink {
                        self.line_ends(ends, stroke.width, geometry, ink);
                    }
                }
                if clipped.is_some() {
                    self.ops.push(Op::PopState);
                }
            }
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
            } => {
                if self.pictures.is_none()
                    && (shadow.is_some() || !effects.is_empty() || tile.is_some())
                {
                    self.warn(PdfWarningKind::EffectDropped);
                }
                let frame = [*x, *y, *w, *h];
                let (kept_x, kept_y) = crop.kept();
                if kept_x <= 0.0 || kept_y <= 0.0 {
                    self.ops.push(Op::PopState);
                    return self.check_memory();
                }
                let dest = destination.unwrap_or(crate::display_list::ImageDestination {
                    x: *x,
                    y: *y,
                    w: *w,
                    h: *h,
                });
                let outline = match path.as_deref() {
                    Some(commands) => shape_path(commands, frame),
                    None => Some(rect_path(frame)),
                };
                let picture = asset_id
                    .as_deref()
                    .and_then(|id| self.picture(primitive, id, dest));
                if shadow.is_some() && self.pictures.is_some() {
                    self.shadow(primitive, picture, placement);
                }
                if let Some((image, opacity)) = picture {
                    let rect = if tile.is_some() && self.pictures.is_some() {
                        PdfRect {
                            x: dest.x * PT,
                            y: dest.y * PT,
                            width: dest.w * PT,
                            height: dest.h * PT,
                        }
                    } else {
                        PdfRect {
                            x: (dest.x - crop.left * dest.w / kept_x) * PT,
                            y: (dest.y - crop.top * dest.h / kept_y) * PT,
                            width: dest.w / kept_x * PT,
                            height: dest.h / kept_y * PT,
                        }
                    };
                    let bounded = !crop.is_whole() || path.is_some();
                    if let Some(outline) = &outline {
                        if bounded {
                            self.ops.push(Op::PushState);
                            self.ops.push(Op::Clip {
                                path: outline.clone(),
                                rule: FillRule::NonZero,
                            });
                        }
                        let upright = self
                            .builder
                            .pictures
                            .quarter_turns
                            .get(&image)
                            .filter(|_| tile.is_none())
                            .and_then(|turn| {
                                let whole = [rect.x, rect.y, rect.width, rect.height];
                                turn.upright(whole, [0.0; 4])
                            });
                        if let Some(photo) = upright {
                            let [x, y, width, height] = photo.rect;
                            self.ops.push(Op::PushState);
                            self.ops.push(Op::Transform(PdfAffine(photo.matrix)));
                            self.ops.push(Op::Image {
                                image,
                                rect: PdfRect {
                                    x,
                                    y,
                                    width,
                                    height,
                                },
                                opacity,
                                alt: None,
                            });
                            self.ops.push(Op::PopState);
                        } else {
                            self.ops.push(Op::Image {
                                image,
                                rect,
                                opacity,
                                alt: None,
                            });
                        }
                        if bounded {
                            self.ops.push(Op::PopState);
                        }
                    }
                } else if asset_id.is_some()
                    || (outline.is_some()
                        && LinkBounds::frame(*x, *y, *w, *h).clipped(clip).visible()
                        && LinkBounds::frame(dest.x, dest.y, dest.w, dest.h).visible())
                {
                    self.warn(PdfWarningKind::ImageUndecodable);
                }
                if let Some(stroke) = stroke
                    && let Some((style, paint)) = self.stroke_of(stroke, frame)
                    && let Some(outline) = outline
                {
                    self.ops.push(Op::StrokePath {
                        path: outline,
                        stroke: style,
                        paint,
                    });
                }
            }
            Primitive::TextBox {
                x,
                y,
                w,
                h,
                paragraphs,
                lines,
                overflow,
                text_shadow,
                ..
            } => {
                if text_shadow.is_some() {
                    self.warn(PdfWarningKind::TextShadowDropped);
                }
                if lines.is_empty() {
                    self.ops.push(Op::PopState);
                    return self.check_memory();
                }
                if !*overflow {
                    clip = Some(LinkBounds::frame(*x, *y, *w, *h).clipped(clip));
                    self.ops.push(Op::PushState);
                    self.ops.push(Op::Clip {
                        path: rect_path([*x, *y, *w, *h]),
                        rule: FillRule::NonZero,
                    });
                }
                for line in lines {
                    for run in &line.runs {
                        self.text_run(run, line)?;
                    }
                    self.check_memory()?;
                }
                self.links(paragraphs, lines, clip);
                if !*overflow {
                    self.ops.push(Op::PopState);
                }
            }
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
                self.ops.push(Op::PushState);
                self.ops.push(Op::Clip {
                    path: rect_path([*x, *y, *w, *h]),
                    rule: FillRule::NonZero,
                });
                let frame = LinkBounds::frame(*x, *y, *w, *h).clipped(clip);
                for child in primitives {
                    self.placed_primitive(child, Some(frame), placement)?;
                }
                self.ops.push(Op::PopState);
            }
            Primitive::Placeholder { x, y, w, h, .. } => {
                if LinkBounds::frame(*x, *y, *w, *h).clipped(clip).visible() {
                    self.warn(PdfWarningKind::OpUnsupported);
                }
            }
        }
        self.ops.push(Op::PopState);
        self.check_memory()
    }

    fn text_run(
        &mut self,
        run: &PositionedTextRun,
        line: &PositionedTextLine,
    ) -> Result<(), RenderError> {
        if run.glyphs.is_empty() {
            if run.font_size_px.is_finite()
                && run.font_size_px > 0.0
                && let Some(color) = parse_color(&run.color)
            {
                self.decorations(run, line, color);
            }
            return Ok(());
        }
        if run.font_id == BROWSER_FONT_ID {
            self.warn(PdfWarningKind::FontSubstituted);
            return Ok(());
        }
        let Some(font) = self.pdf_font(FontId::from_u32(run.font_id)) else {
            self.warn(PdfWarningKind::FontSubstituted);
            return Ok(());
        };
        let Some(color) = parse_color(&run.color) else {
            self.warn(PdfWarningKind::Other);
            return Ok(());
        };
        if !run.font_size_px.is_finite() || run.font_size_px <= 0.0 {
            self.warn(PdfWarningKind::Other);
            return Ok(());
        }
        if let Some(fitted) = crate::fitted::fitted_run(self.fonts, run, line.baseline) {
            self.check_memory()?;
            let first_op = self.ops.len();
            let first_index = self.reading_index;
            let memory = self.memory;
            if !self.fitted_text(run, font, color, &fitted)? {
                self.ops.truncate(first_op);
                self.reading_index = first_index;
                self.memory = memory;
                self.warn(PdfWarningKind::TextUnmapped);
                return Ok(());
            }
            self.decorations(run, line, color);
            return Ok(());
        }
        let size = run.font_size_px * PT;
        let Some(origin_x) = run
            .glyphs
            .iter()
            .map(|glyph| glyph.x + glyph.x_offset)
            .find(|x| x.is_finite())
        else {
            return Ok(());
        };
        let baseline = line.baseline;
        let mut glyphs = Vec::with_capacity(run.glyphs.len());
        for glyph in &run.glyphs {
            let Ok(id) = u16::try_from(glyph.glyph_id) else {
                self.warn(PdfWarningKind::TextUnmapped);
                return Ok(());
            };
            let x = glyph.x + glyph.x_offset;
            let y = glyph.y_offset;
            if !x.is_finite() || !y.is_finite() || !glyph.advance.is_finite() {
                self.warn(PdfWarningKind::TextUnmapped);
                return Ok(());
            }
            glyphs.push(Glyph {
                id,
                x: (x - origin_x) * PT,
                y: (y - baseline) * PT,
                advance: glyph.advance * PT,
            });
        }
        let clusters = clusters_for(run);
        let level = bidi_paragraphs(&run.text, BaseDirection::Auto)
            .first()
            .map_or(0, |paragraph| paragraph.base_level & 1);
        let mut paint_color = color;
        let (mode, group_alpha) =
            text_mode(synthetic_bold(self.fonts, run), size, &mut paint_color);
        let glyph_run = Op::GlyphRun(GlyphRun {
            font,
            size,
            origin: Point {
                x: origin_x * PT,
                y: baseline * PT,
            },
            glyphs,
            clusters,
            text: run.text.clone(),
            level,
            paint: PdfPaint::Solid(paint_color),
            mode,
            reading_index: self.reading_index,
        });
        self.ops.push(if group_alpha < 1.0 {
            Op::Group {
                opacity: group_alpha,
                ops: vec![glyph_run],
            }
        } else {
            glyph_run
        });
        self.reading_index += 1;
        self.decorations(run, line, color);
        Ok(())
    }

    fn fitted_text(
        &mut self,
        run: &PositionedTextRun,
        font: PdfFontId,
        color: Color,
        fitted: &[crate::fitted::FittedGlyph],
    ) -> Result<bool, RenderError> {
        let face = FontId::from_u32(run.font_id);
        let Ok(scale) = self.fonts.advance_scale(face) else {
            return Ok(false);
        };
        let size = run.font_size_px * PT;
        let mut paint_color = color;
        let (mode, group_alpha) =
            text_mode(synthetic_bold(self.fonts, run), size, &mut paint_color);
        let (first_op, memory) = (self.ops.len(), self.memory);
        for piece in fitted.chunk_by(|a, b| a.source.piece == b.source.piece) {
            let first = &piece[0];
            let Some(text) = run.text.get(first.source.piece.clone()) else {
                return Ok(false);
            };
            let stretch = scale * first.stretch;
            let origin = Point {
                x: first.x * PT,
                y: first.y * PT,
            };
            let shift = origin.x - origin.x * stretch;
            if !shift.is_finite() || !origin.y.is_finite() || stretch <= 0.0 {
                return Ok(false);
            }
            let mut glyphs = Vec::with_capacity(piece.len());
            for glyph in piece {
                let x = (glyph.x - first.x) * PT / stretch;
                let y = (glyph.y - first.y) * PT;
                let advance = glyph.source.advance * PT / stretch;
                if !x.is_finite()
                    || !y.is_finite()
                    || !advance.is_finite()
                    || !text.is_char_boundary(glyph.source.cluster)
                {
                    return Ok(false);
                }
                let Ok(id) = u16::try_from(glyph.glyph_id) else {
                    return Ok(false);
                };
                glyphs.push(Glyph { id, x, y, advance });
            }
            let clusters = glyph_clusters(piece.iter().map(|g| g.source.cluster), text.len());
            let level = bidi_paragraphs(text, BaseDirection::Auto)
                .first()
                .map_or(0, |paragraph| paragraph.base_level & 1);
            if stretch != 1.0 {
                let matrix = PdfAffine([stretch, 0.0, 0.0, 1.0, shift, 0.0]);
                self.ops.push(Op::PushState);
                self.ops.push(Op::Transform(matrix));
            }
            self.ops.push(Op::GlyphRun(GlyphRun {
                font,
                size,
                origin,
                glyphs,
                clusters,
                text: text.to_owned(),
                level,
                paint: PdfPaint::Solid(paint_color),
                mode: mode.clone(),
                reading_index: self.reading_index,
            }));
            self.reading_index += 1;
            if stretch != 1.0 {
                self.ops.push(Op::PopState);
            }
            self.check_memory()?;
        }
        if group_alpha < 1.0 {
            let ops = self.ops.split_off(first_op);
            self.ops.push(Op::Group {
                opacity: group_alpha,
                ops,
            });
            self.memory = memory;
            self.check_memory()?;
        }
        Ok(true)
    }

    fn decorations(&mut self, run: &PositionedTextRun, line: &PositionedTextLine, color: Color) {
        let baseline = line.baseline - run.baseline_offset_px;
        if run.underline {
            let thickness = (run.font_size_px * 0.05).max(1.0);
            self.decoration(run, baseline + run.font_size_px * 0.08, thickness, color);
        }
        let thickness = (run.font_size_px * 0.05).max(1.0);
        let y = baseline - run.font_size_px * 0.3;
        match run.strike.as_deref() {
            Some("sngStrike") => self.decoration(run, y, thickness, color),
            Some("dblStrike") => {
                self.decoration(run, y - thickness, thickness, color);
                self.decoration(run, y + thickness, thickness, color);
            }
            _ => {}
        }
    }

    fn decoration(&mut self, run: &PositionedTextRun, y: f32, thickness: f32, color: Color) {
        if !run.x.is_finite() || !y.is_finite() || !run.width.is_finite() || run.width <= 0.0 {
            return;
        }
        let path = rect_path([run.x, y, run.width, thickness]);
        self.ops.push(Op::FillPath {
            path,
            rule: FillRule::NonZero,
            paint: PdfPaint::Solid(color),
        });
    }

    fn link_target(&mut self, target: &TextLinkTarget) -> Option<LinkTarget> {
        match target {
            TextLinkTarget::Url { href } => url_target(href).or_else(|| {
                self.warn(PdfWarningKind::LinkSchemeRejected);
                None
            }),
            other => (self.destination)(other).map(LinkTarget::Dest).or_else(|| {
                self.warn(PdfWarningKind::DestinationMissing {
                    name: destination_name(other),
                });
                None
            }),
        }
    }

    fn shape_link(&mut self, link: &ShapeLink) {
        let (frame, transform, target) = match link {
            ShapeLink::Link {
                frame,
                transform,
                target,
            } => (*frame, *transform, target),
            ShapeLink::Warning(kind) => return self.warn(kind.clone()),
        };
        let Some(target) = self.link_target(target) else {
            return;
        };
        let [mut x, mut y, mut w, mut h] = frame;
        if w == 0.0 && h > 0.0 {
            x -= 3.0;
            w = 6.0;
        } else if h == 0.0 && w > 0.0 {
            y -= 3.0;
            h = 6.0;
        }
        let Some(rect) = LinkBounds::frame(x, y, w, h).rect() else {
            return self.warn(PdfWarningKind::OpUnsupported);
        };
        // Without the state around it, the writer would join neighbours with one target.
        self.ops.push(Op::PushState);
        if let Some(affine) = frame_affine(frame, transform) {
            self.ops.push(Op::Transform(affine));
        }
        self.ops.push(Op::Link {
            rects: vec![rect],
            target,
        });
        self.ops.push(Op::PopState);
    }

    fn links(
        &mut self,
        paragraphs: &[TextParagraph],
        lines: &[PositionedTextLine],
        clip: Option<LinkBounds>,
    ) {
        if paragraphs
            .iter()
            .all(|paragraph| paragraph.links.is_empty())
        {
            return;
        }
        let mut ranges = Vec::new();
        let mut base = 0u32;
        for paragraph in paragraphs {
            let length: usize = paragraph
                .runs
                .iter()
                .map(|run| run.text.encode_utf16().count())
                .sum();
            let limit = base.saturating_add(u32::try_from(length).unwrap_or(u32::MAX));
            ranges.extend(paragraph.links.iter().map(|link| (base, limit, link)));
            base = limit.saturating_add(1);
        }
        let mut areas = vec![Vec::<(usize, usize, LinkBounds)>::new(); ranges.len()];
        let mut next = 0;
        let mut owner = |run: &PositionedTextRun, cluster: u32| {
            if run.start >= run.end {
                return None;
            }
            while let Some(&(base, limit, link)) = ranges.get(next) {
                if cluster < base.saturating_add(link.end).min(limit) {
                    return (cluster >= base.saturating_add(link.start)
                        && run.start >= base
                        && run.end <= limit)
                        .then_some(next);
                }
                next += 1;
            }
            None
        };
        let mut visual = Vec::new();
        for (index, line) in lines.iter().enumerate() {
            visual.clear();
            for run in &line.runs {
                let baseline = line.baseline - run.baseline_offset_px;
                for glyph in &run.glyphs {
                    let left = glyph.x + glyph.x_offset;
                    let bounds = LinkBounds {
                        left,
                        right: left + glyph.advance,
                        top: baseline - run.font_size_px * 0.85,
                        bottom: baseline + run.font_size_px * 0.2,
                    };
                    if bounds.visible() {
                        visual.push((bounds, owner(run, glyph.cluster), run.font_size_px));
                    }
                }
            }
            visual.sort_unstable_by(|a, b| a.0.left.total_cmp(&b.0.left));
            let columns = visual.chunk_by(|a, b| a.0.left == b.0.left);
            for (column, group) in columns.enumerate() {
                for &(bounds, owner, size) in group {
                    let Some(owner) = owner else { continue };
                    let spans = &mut areas[owner];
                    if let Some((row, last, area)) = spans.last_mut()
                        && *row == index
                        && column <= *last + 1
                        && area.touches(bounds, size)
                    {
                        area.include(bounds);
                        *last = column;
                    } else {
                        spans.push((index, column, bounds));
                    }
                }
            }
        }
        for ((_, _, link), spans) in ranges.into_iter().zip(areas) {
            let rects: Vec<_> = spans
                .into_iter()
                .filter_map(|(_, _, bounds)| bounds.clipped(clip).rect())
                .collect();
            if rects.is_empty() {
                continue;
            }
            if let Some(target) = self.link_target(&link.target) {
                self.ops.push(Op::Link { rects, target });
            }
        }
    }
}

fn url_target(href: &str) -> Option<LinkTarget> {
    let href = href.trim();
    let allowed = href.split_once(':').is_some_and(|(scheme, _)| {
        ["http", "https", "mailto"]
            .iter()
            .any(|name| scheme.eq_ignore_ascii_case(name))
    });
    (allowed && !href.chars().any(char::is_control)).then(|| LinkTarget::Uri(href.to_owned()))
}

/// How a link target is named in warnings and destination names.
fn destination_name(target: &TextLinkTarget) -> String {
    match target {
        TextLinkTarget::Slide { index } => format!("slide-{index}"),
        TextLinkTarget::Jump { jump } => jump.clone(),
        TextLinkTarget::Url { href } => href.clone(),
    }
}

/// Where the links of whole shapes in one deck come from. It reads each part once, for all slides.
#[doc(hidden)]
pub struct DeckLinks<'a> {
    pub(crate) package: &'a PptxPackage,
    pub(crate) slides: &'a [Option<String>],
    pub(crate) clicks: HashMap<(String, bool), Option<ShapeClicks>>,
}

impl<'a> DeckLinks<'a> {
    /// `slides` holds the deck's source part paths in order.
    pub fn new(package: &'a PptxPackage, slides: &'a [Option<String>]) -> Self {
        Self {
            package,
            slides,
            clicks: HashMap::new(),
        }
    }
}

pub(crate) struct ShapeClicks {
    pub part: String,
    pub targets: BTreeMap<u32, ShapeClick>,
}

pub(crate) enum ShapeLink {
    Link {
        frame: [f32; 4],
        transform: SlideTransform,
        target: TextLinkTarget,
    },
    Warning(PdfWarningKind),
}

#[derive(Clone, Copy)]
struct LinkBounds {
    left: f32,
    top: f32,
    right: f32,
    bottom: f32,
}

impl LinkBounds {
    fn frame(x: f32, y: f32, w: f32, h: f32) -> Self {
        Self {
            left: x,
            top: y,
            right: x + w,
            bottom: y + h,
        }
    }

    fn include(&mut self, other: Self) {
        self.left = self.left.min(other.left);
        self.top = self.top.min(other.top);
        self.right = self.right.max(other.right);
        self.bottom = self.bottom.max(other.bottom);
    }

    /// Whether `other` lies beside or over this area, with at most `gap` between them.
    fn touches(self, other: Self, gap: f32) -> bool {
        other.left <= self.right + gap && other.right >= self.left - gap
    }

    fn clipped(self, clip: Option<Self>) -> Self {
        let Some(clip) = clip else {
            return self;
        };
        Self {
            left: self.left.max(clip.left),
            top: self.top.max(clip.top),
            right: self.right.min(clip.right),
            bottom: self.bottom.min(clip.bottom),
        }
    }

    fn local(self, affine: PdfAffine) -> Self {
        if !self.visible() {
            return self;
        }
        let [a, b, c, d, e, f] = affine.0;
        let x = (self.left + self.right) * 0.5 - e / PT;
        let y = (self.top + self.bottom) * 0.5 - f / PT;
        let w = (self.right - self.left) * 0.5;
        let h = (self.bottom - self.top) * 0.5;
        let dx = a.abs() * w + b.abs() * h;
        let dy = c.abs() * w + d.abs() * h;
        Self {
            left: a * x + b * y - dx,
            top: c * x + d * y - dy,
            right: a * x + b * y + dx,
            bottom: c * x + d * y + dy,
        }
    }

    fn visible(self) -> bool {
        self.left < self.right
            && self.top < self.bottom
            && (self.right - self.left).is_finite()
            && (self.bottom - self.top).is_finite()
    }

    fn rect(self) -> Option<PdfRect> {
        self.visible().then_some(PdfRect {
            x: self.left * PT,
            y: self.top * PT,
            width: (self.right - self.left) * PT,
            height: (self.bottom - self.top) * PT,
        })
    }
}

fn clusters_for(run: &PositionedTextRun) -> Vec<Cluster> {
    let offsets = crate::fitted::utf16_to_byte(&run.text);
    let text_len = run.text.len();
    let byte_of = |glyph: &crate::display_list::PositionedGlyph| -> usize {
        let offset = glyph.cluster.saturating_sub(run.start) as usize;
        let byte = offsets.get(offset).copied().unwrap_or(text_len);
        let mut byte = byte.min(text_len);
        while byte > 0 && !run.text.is_char_boundary(byte) {
            byte -= 1;
        }
        byte
    };
    glyph_clusters(run.glyphs.iter().map(byte_of), text_len)
}

fn glyph_clusters(starts: impl Iterator<Item = usize>, text_len: usize) -> Vec<Cluster> {
    let mut clusters: Vec<Cluster> = Vec::with_capacity(starts.size_hint().0);
    for (index, start) in starts.enumerate() {
        let index = index as u32;
        let start = start as u32;
        if let Some(last) = clusters.last_mut().filter(|c| c.text.start == start) {
            last.glyphs.end = index + 1;
            continue;
        }
        clusters.push(Cluster {
            glyphs: index..index + 1,
            text: start..start,
        });
    }
    let mut end = text_len as u32;
    if clusters
        .windows(2)
        .all(|c| c[0].text.start < c[1].text.start)
    {
        for cluster in clusters.iter_mut().rev() {
            cluster.text.end = end;
            end = cluster.text.start;
        }
    } else {
        let mut first = vec![None; text_len + 1];
        for (index, cluster) in clusters.iter().enumerate() {
            first[cluster.text.start as usize].get_or_insert(index);
        }
        for index in first.into_iter().rev().flatten() {
            clusters[index].text.end = end;
            end = clusters[index].text.start;
        }
    }
    clusters
}

fn synthetic_bold(fonts: &FontStore, run: &PositionedTextRun) -> bool {
    run.bold
        && !fonts
            .face_is_bold(FontId::from_u32(run.font_id))
            .unwrap_or(false)
}

fn text_mode(synthetic: bool, size: f32, color: &mut Color) -> (TextMode, f32) {
    if !synthetic {
        return (TextMode::Fill, 1.0);
    }
    let group_alpha = f32::from(color.a) / 255.0;
    color.a = 255;
    (
        TextMode::FillStroke(PdfStroke {
            width: size * EMBOLDEN_EM_PER_SIDE * 2.0,
            cap: ooxml_pdf::LineCap::Butt,
            join: LineJoin::Round,
            miter_limit: 10.0,
            dash: None,
        }),
        group_alpha,
    )
}

fn parse_color(value: &str) -> Option<Color> {
    let value = value.trim();
    if value.eq_ignore_ascii_case("none") || value.eq_ignore_ascii_case("transparent") {
        return Some(Color {
            r: 0,
            g: 0,
            b: 0,
            a: 0,
        });
    }
    let hex = value.strip_prefix('#').unwrap_or(value);
    if !hex.bytes().all(|byte| byte.is_ascii_hexdigit()) {
        return None;
    }
    let parse = |text: &str| u8::from_str_radix(text, 16).ok();
    match hex.len() {
        3 | 4 => {
            let mut channels = Vec::with_capacity(4);
            for character in hex.chars() {
                let digit = character.to_digit(16)?;
                channels.push((digit * 16 + digit) as u8);
            }
            let alpha = if channels.len() == 4 {
                channels[3]
            } else {
                255
            };
            Some(Color {
                r: channels[0],
                g: channels[1],
                b: channels[2],
                a: alpha,
            })
        }
        6 | 8 => {
            let alpha = if hex.len() == 8 {
                parse(&hex[6..8])?
            } else {
                255
            };
            Some(Color {
                r: parse(&hex[0..2])?,
                g: parse(&hex[2..4])?,
                b: parse(&hex[4..6])?,
                a: alpha,
            })
        }
        _ => None,
    }
}

fn dash_pattern(stroke: &crate::display_list::Stroke) -> Option<Vec<f32>> {
    let width = stroke.width;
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
        _ if stroke.dashed => return Some(vec![(width * 2.0).max(3.0), width.max(2.0)]),
        _ => return None,
    };
    Some(units.iter().map(|unit| (unit * width).max(1.0)).collect())
}

fn rect_path([x, y, w, h]: [f32; 4]) -> PdfPath {
    PdfPath(vec![
        PathSeg::MoveTo(Point {
            x: x * PT,
            y: y * PT,
        }),
        PathSeg::LineTo(Point {
            x: (x + w) * PT,
            y: y * PT,
        }),
        PathSeg::LineTo(Point {
            x: (x + w) * PT,
            y: (y + h) * PT,
        }),
        PathSeg::LineTo(Point {
            x: x * PT,
            y: (y + h) * PT,
        }),
        PathSeg::Close,
    ])
}

/// Maps a geometry path, whose coordinates are fractions of `bounds`, to page space in points.
fn shape_path(commands: &[GeometryPathCommand], bounds: [f32; 4]) -> Option<PdfPath> {
    let [x, y, w, h] = bounds;
    if !x.is_finite() || !y.is_finite() || !w.is_finite() || !h.is_finite() || w < 0.0 || h < 0.0 {
        return None;
    }
    let point = |px: f64, py: f64| -> Option<Point> {
        let px = x + px as f32 * w;
        let py = y + py as f32 * h;
        (px.is_finite() && py.is_finite()).then_some(Point {
            x: px * PT,
            y: py * PT,
        })
    };
    let mut segments = Vec::with_capacity(commands.len() + 1);
    let mut current = Point { x: 0.0, y: 0.0 };
    for command in commands {
        match *command {
            GeometryPathCommand::Move { x: px, y: py } => {
                let point = point(px, py)?;
                segments.push(PathSeg::MoveTo(point));
                current = point;
            }
            GeometryPathCommand::Line { x: px, y: py } => {
                let point = point(px, py)?;
                segments.push(PathSeg::LineTo(point));
                current = point;
            }
            GeometryPathCommand::Quad {
                cpx,
                cpy,
                x: px,
                y: py,
            } => {
                let control = point(cpx, cpy)?;
                let end = point(px, py)?;
                let first = Point {
                    x: current.x + (control.x - current.x) * 2.0 / 3.0,
                    y: current.y + (control.y - current.y) * 2.0 / 3.0,
                };
                let second = Point {
                    x: end.x + (control.x - end.x) * 2.0 / 3.0,
                    y: end.y + (control.y - end.y) * 2.0 / 3.0,
                };
                segments.push(PathSeg::CubicTo(first, second, end));
                current = end;
            }
            GeometryPathCommand::Cubic {
                cp1x,
                cp1y,
                cp2x,
                cp2y,
                x: px,
                y: py,
            } => {
                let first = point(cp1x, cp1y)?;
                let second = point(cp2x, cp2y)?;
                let end = point(px, py)?;
                segments.push(PathSeg::CubicTo(first, second, end));
                current = end;
            }
            GeometryPathCommand::Close => segments.push(PathSeg::Close),
        }
    }
    if segments.is_empty() {
        return None;
    }
    if !matches!(segments[0], PathSeg::MoveTo(_)) {
        segments.insert(0, PathSeg::MoveTo(current));
    }
    Some(PdfPath(segments))
}

fn local_affine(primitive: &Primitive) -> Option<PdfAffine> {
    let (x, y, w, h, transform): (f32, f32, f32, f32, SlideTransform) = match primitive {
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
        } => (*x, *y, *w, *h, *transform),
    };
    frame_affine([x, y, w, h], transform)
}

fn frame_affine([x, y, w, h]: [f32; 4], transform: SlideTransform) -> Option<PdfAffine> {
    if transform.is_identity() {
        return None;
    }
    if !x.is_finite()
        || !y.is_finite()
        || !w.is_finite()
        || !h.is_finite()
        || !transform.rotation_deg.is_finite()
    {
        return None;
    }
    let center_x = x + w / 2.0;
    let center_y = y + h / 2.0;
    let radians = transform.rotation_deg.to_radians();
    let (sin, cos) = radians.sin_cos();
    let scale_x = if transform.flip_h { -1.0 } else { 1.0 };
    let scale_y = if transform.flip_v { -1.0 } else { 1.0 };
    let a = cos * scale_x;
    let b = sin * scale_x;
    let c = -sin * scale_y;
    let d = cos * scale_y;
    let e = center_x - a * center_x - c * center_y;
    let f = center_y - b * center_x - d * center_y;
    Some(PdfAffine([a, b, c, d, e * PT, f * PT]))
}

#[cfg(test)]
mod tests {
    use super::*;
    use crate::display_list::{PositionedGlyph, TextAnchor, TextLink, TextRun};

    const FONT: &[u8] = include_bytes!("../../ooxml-text/tests/fonts/LiberationSans-Regular.ttf");

    fn paint<'a>(builder: &'a mut PdfBuilder, fonts: &'a FontStore) -> SlidePaint<'a> {
        SlidePaint {
            builder,
            fonts,
            media: &|_| None,
            pictures: None,
            assets: None,
            page: 0,
            slide_size: [200.0, 100.0],
            destination: &|_| None,
            ops: Vec::new(),
            memory: OpMemory::default(),
            reading_index: 0,
        }
    }

    fn run(text: &str, start: u32) -> PositionedTextRun {
        let mut glyphs = Vec::new();
        let mut utf16 = 0u32;
        for (index, character) in text.chars().enumerate() {
            glyphs.push(PositionedGlyph {
                glyph_id: index as u32 + 1,
                cluster: start + utf16,
                x: index as f32 * 10.0,
                advance: 10.0,
                x_offset: 0.0,
                y_offset: 20.0,
            });
            if !character.is_ascii() {
                glyphs.push(PositionedGlyph {
                    glyph_id: index as u32 + 100,
                    cluster: start + utf16 + character.len_utf16() as u32,
                    x: index as f32 * 10.0 + 5.0,
                    advance: 0.0,
                    x_offset: 0.0,
                    y_offset: 20.0,
                });
            }
            utf16 += character.len_utf16() as u32;
        }
        PositionedTextRun {
            text: text.to_owned(),
            start,
            end: start + utf16,
            x: 0.0,
            width: utf16 as f32 * 10.0,
            font_id: 0,
            font_family: "Arial".into(),
            font_size_px: 16.0,
            bold: false,
            italic: false,
            underline: false,
            strike: None,
            color: "#000000".into(),
            letter_spacing_px: 0.0,
            baseline_offset_px: 0.0,
            kerning: true,
            glyphs,
        }
    }

    fn line(text: &str, start: u32, baseline: f32) -> PositionedTextLine {
        let run = run(text, start);
        PositionedTextLine {
            column_offset: 0.0,
            x: 0.0,
            y: baseline - 16.0,
            width: run.width,
            height: 20.0,
            baseline,
            start,
            end: run.end,
            runs: vec![run],
            caret_stops: Vec::new(),
        }
    }

    fn paragraph(text: &str, links: &[(u32, u32, &str)]) -> TextParagraph {
        TextParagraph {
            align: None,
            level: 0,
            languages: Vec::new(),
            runs: vec![TextRun {
                text: text.into(),
                font_family: "Arial".into(),
                font_size_pt: 12.0,
                bold: false,
                italic: false,
                underline: false,
                color: "#000000".into(),
            }],
            links: links
                .iter()
                .map(|&(start, end, href)| TextLink {
                    start,
                    end,
                    target: TextLinkTarget::Url { href: href.into() },
                })
                .collect(),
        }
    }

    fn links(paragraphs: &[TextParagraph], lines: &[PositionedTextLine]) -> Vec<Op> {
        let mut builder = PdfBuilder::new();
        let fonts = FontStore::new();
        let mut paint = paint(&mut builder, &fonts);
        paint.links(paragraphs, lines, None);
        paint.ops
    }

    #[test]
    fn a_bookmark_joins_blanks_and_reads_nothing_behind_its_last_character() {
        let read = std::cell::Cell::new(0);
        let text = |paragraphs: &[&[&str]]| {
            read.set(0);
            bookmark_text(paragraphs.iter().map(|runs| {
                runs.iter().map(|run| {
                    read.set(read.get() + 1);
                    (None, *run)
                })
            }))
        };
        let long = "界".repeat(1000);
        assert_eq!(text(&[&[" \t\n"]]), None);
        assert_eq!(
            text(&[&["a \t", " b"], &["", "c "]]).as_deref(),
            Some("a b c")
        );
        assert_eq!(text(&[&["  ", &long, "x"], &["y"]]), Some(long.clone()));
        assert_eq!(read.get(), 2);
        assert_eq!(text(&[&[&long[3..]], &["x"]]).as_deref(), Some(&long[3..]));
        assert_eq!(read.get(), 1);
        assert_eq!(
            text(&[&[&(long.clone() + &" ".repeat(99_000)), "x"]]),
            Some(long)
        );
        assert_eq!(read.get(), 1);

        // A symbol font has its blank at U+F020: blanks in front take no room.
        let blanks = "\u{f020}".repeat(5000);
        let runs = [(SymbolFont::named("Wingdings"), &*blanks), (None, "Title")];
        assert_eq!(
            bookmark_text([runs.into_iter()].into_iter()).as_deref(),
            Some("Title")
        );
    }

    #[test]
    fn page_limit_counts_finished_slides_and_their_gradient_stops() {
        let fonts = FontStore::new();
        let list = SurfaceDisplayList {
            contract_version: crate::display_list::CONTRACT_VERSION,
            width: 200.0,
            height: 100.0,
            background: Some(Paint::Gradient {
                gradient_type: GradientType::Linear,
                angle_deg: None,
                stops: (0..=255)
                    .map(|i| crate::display_list::GradientStop {
                        position: i as f32 / 255.0,
                        color: format!("#{i:02X}0000"),
                    })
                    .collect(),
            }),
            primitives: Vec::new(),
            alt_text: Default::default(),
            title_shape: None,
        };
        let slide = |index| PdfSlide {
            list: &list,
            fonts: &fonts,
            media: &|_| None,
            index,
            destination: &|_| None,
        };
        let mut builder = PdfBuilder::new();
        builder.add_slide(slide(0)).unwrap();
        let limit = builder.page_memory;
        assert!(limit >= 256 * size_of::<ooxml_pdf::GradientStop>() as u64);
        builder.add_slide(slide(1)).unwrap();
        let (document, _) = builder.finish();
        let output = ooxml_pdf::write(&document, &Default::default()).unwrap();
        assert!(output.bytes.starts_with(b"%PDF-"));

        let mut limited = PdfBuilder::new();
        limited.max_page_memory = limit;
        limited.add_slide(slide(0)).unwrap();
        let Err(RenderError::ResourceLimit(message)) = limited.add_slide(slide(1)) else {
            panic!("expected the second slide to exceed the limit")
        };
        assert_eq!(message, format!("PDF pages exceed {limit} bytes"));
        assert_eq!(limited.page_count(), 1);

        let mut warned = PdfBuilder::new();
        let kind = PdfWarningKind::DestinationMissing {
            name: "slide-2".into(),
        };
        warned.add_warning(warning(Some(0), kind.clone()));
        let bytes = warned.page_memory;
        assert!(bytes >= (size_of::<PdfWarning>() + "slide-2".len()) as u64);
        paint(&mut warned, &fonts).warn(kind);
        assert_eq!(warned.page_memory, bytes);
        warned.max_page_memory = limit + bytes - 1;
        assert!(matches!(
            warned.add_slide(slide(0)),
            Err(RenderError::ResourceLimit(_))
        ));
    }

    #[test]
    fn a_single_fitted_line_stops_at_the_page_limit() {
        let mut fonts = FontStore::new();
        fonts.register_slice(FONT).unwrap();
        let mut builder = PdfBuilder::new();
        builder.max_page_memory = 4096;
        let mut paint = paint(&mut builder, &fonts);
        let mut frame = linked_box(true, 0.0);
        let Primitive::TextBox { lines, .. } = &mut frame else {
            unreachable!()
        };
        lines[0] = line(&"a".repeat(4096), 0, 20.0);
        for glyph in &mut lines[0].runs[0].glyphs {
            glyph.advance = 8.0;
        }
        let Err(RenderError::ResourceLimit(message)) = paint.primitive(&frame, None) else {
            panic!("expected the first line to exceed the limit")
        };
        assert_eq!(message, "PDF pages exceed 4096 bytes");
        assert!((1..64).contains(&paint.ops.len()));
        assert!(paint.reading_index > 0);
        assert!(paint.builder.warnings().is_empty());
    }

    #[test]
    fn glyphless_tabs_only_paint_their_decorations() {
        let mut builder = PdfBuilder::new();
        let fonts = FontStore::new();
        let mut paint = paint(&mut builder, &fonts);
        let line = line("\t", 0, 60.0);
        let mut tab = run("\t", 0);
        tab.glyphs.clear();
        tab.x = 8.0;
        tab.width = 120.0;
        tab.font_size_px = 40.0;
        tab.baseline_offset_px = 4.0;
        tab.color = "#123456".into();
        for (underline, strike, ys) in [
            (true, None, &[59.2][..]),
            (false, Some("sngStrike"), &[44.0][..]),
            (false, Some("dblStrike"), &[42.0, 46.0][..]),
            (false, None, &[][..]),
        ] {
            tab.underline = underline;
            tab.strike = strike.map(str::to_owned);
            paint.ops.clear();
            paint.text_run(&tab, &line).unwrap();
            assert_eq!(paint.ops.len(), ys.len());
            for (op, &y) in paint.ops.iter().zip(ys) {
                let Op::FillPath { path, paint, .. } = op else {
                    panic!("expected a filled rectangle")
                };
                assert_eq!(path, &rect_path([8.0, y, 120.0, 2.0]));
                assert_eq!(paint, &PdfPaint::Solid(parse_color("#123456").unwrap()));
            }
        }
        assert!(builder.warnings().is_empty());
    }

    #[test]
    fn a_mixed_direction_link_skips_the_intervening_digit() {
        let spans = [(0, 1, "https://a"), (1, 3, "https://b")];
        for spans in [&spans[1..], &spans[..]] {
            let mut mixed = line("1aש", 0, 20.0);
            mixed.runs = vec![run("1", 0), run("aש", 1)];
            mixed.runs[0].glyphs[0].x = 10.0;
            mixed.runs[1].glyphs[0].x = 20.0;
            mixed.runs[1].glyphs[1].x = 0.0;
            let ops = links(&[paragraph("1aש", spans)], &[mixed]);
            assert_eq!(ops.len(), spans.len());
            for (op, &(_, _, href)) in ops.iter().zip(spans) {
                let Op::Link { target, rects } = op else {
                    panic!("expected a link")
                };
                assert_eq!(target, &LinkTarget::Uri(href.into()));
                let positions: Vec<_> = rects.iter().map(|r| (r.x / PT, r.width / PT)).collect();
                if href == "https://b" {
                    assert_eq!(positions, [(0.0, 10.0), (20.0, 10.0)]);
                } else {
                    assert_eq!(positions, [(10.0, 10.0)]);
                }
            }
        }
    }

    #[test]
    fn three_linked_words_stay_together_across_marks_and_equal_left_edges() {
        let mut words = line("one two six!?", 0, 20.0);
        let glyphs = &mut words.runs[0].glyphs;
        glyphs[11].x = 45.0;
        glyphs[11].advance = 0.0;
        glyphs[12].x = 50.0;
        let mut mark = glyphs[0].clone();
        mark.x_offset = -2.0;
        mark.advance = 0.0;
        glyphs.insert(1, mark);
        let ops = links(
            &[paragraph("one two six!?", &[(0, 11, "https://a")])],
            &[words],
        );
        let [Op::Link { rects, .. }] = ops.as_slice() else {
            panic!("expected one link")
        };
        assert_eq!(rects.len(), 1);
        assert_eq!((rects[0].x, rects[0].width), (0.0, 110.0 * PT));
    }

    #[test]
    fn identical_labels_use_story_offsets_and_skip_bullets() {
        let paragraphs = [
            paragraph("go", &[(0, 2, "https://a")]),
            paragraph("go", &[(0, 2, "https://b")]),
        ];
        let mut first = line("go", 0, 20.0);
        let mut bullet = run("*", 0);
        bullet.end = 0;
        bullet.glyphs[0].x = -10.0;
        first.runs.insert(0, bullet);
        let ops = links(&paragraphs, &[first, line("go", 3, 40.0)]);
        assert_eq!(ops.len(), 2);
        let expected = [("https://a", 20.0), ("https://b", 40.0)];
        for (op, (href, baseline)) in ops.iter().zip(expected) {
            let Op::Link { target, rects } = op else {
                panic!("expected a link")
            };
            assert_eq!(target, &LinkTarget::Uri(href.into()));
            assert_eq!(rects[0].x, 0.0);
            assert_eq!(rects[0].y, (baseline - 16.0 * 0.85) * PT);
            assert_eq!(rects[0].width, 20.0 * PT);
        }
    }

    #[test]
    fn links_follow_breaks_tabs_and_displayed_slide_numbers() {
        let spans = [(3, 4, "http://a"), (5, 6, "http://b"), (8, 9, "http://c")];
        let paragraphs = [
            paragraph("😀\na\tb10c", &spans),
            paragraph("d", &[(0, 1, "https://d")]),
        ];
        let mut second = line("a\tb10c", 3, 40.0);
        second.runs[0].glyphs.remove(1);
        let lines = [line("😀", 0, 20.0), second, line("d", 10, 60.0)];
        let ops = links(&paragraphs, &lines);
        assert_eq!(ops.len(), 4);
        for (op, x) in ops.iter().zip([0.0, 20.0, 50.0, 0.0]) {
            let Op::Link { rects, .. } = op else {
                panic!("expected a link")
            };
            assert_eq!(rects[0].x, x * PT);
            assert_eq!(rects[0].width, 10.0 * PT);
        }
    }

    #[test]
    fn wrapped_link_has_one_target_and_two_rectangles() {
        let ops = links(
            &[paragraph("abcd", &[(0, 4, "https://a")])],
            &[line("ab", 0, 20.0), line("cd", 2, 40.0)],
        );
        let [Op::Link { rects, .. }] = ops.as_slice() else {
            panic!()
        };
        assert_eq!(rects.len(), 2);
        assert!(rects[0].y < rects[1].y);
    }

    #[test]
    fn a_link_split_by_the_line_direction_keeps_two_rectangles() {
        let mut mixed = line("abcd", 0, 20.0);
        for (glyph, x) in mixed.runs[0].glyphs.iter_mut().zip([0.0, 10.0, 90.0, 80.0]) {
            glyph.x = x;
        }
        let ops = links(&[paragraph("abcd", &[(0, 4, "https://a")])], &[mixed]);
        let [Op::Link { rects, .. }] = ops.as_slice() else {
            panic!()
        };
        let spans: Vec<_> = rects
            .iter()
            .map(|rect| (rect.x / PT, rect.width / PT))
            .collect();
        assert_eq!(spans, [(0.0, 20.0), (80.0, 20.0)]);
    }

    #[test]
    fn colour_stops_at_the_same_place_keep_the_file_order() {
        let mut builder = PdfBuilder::new();
        let fonts = FontStore::new();
        let stops =
            [(0.0, "#FF0000"), (-0.0, "#00FF00"), (1.0, "#0000FF")].map(|(position, color)| {
                crate::display_list::GradientStop {
                    position,
                    color: color.into(),
                }
            });
        let Some(PdfPaint::Linear(gradient)) = paint(&mut builder, &fonts).gradient(
            GradientType::Linear,
            None,
            &stops,
            [0.0, 0.0, 10.0, 10.0],
        ) else {
            panic!("expected a linear gradient")
        };
        let red: Vec<_> = gradient.stops.iter().map(|stop| stop.color.r).collect();
        assert_eq!(red, [255, 0, 0]);
    }

    fn linked_box(overflow: bool, rotation_deg: f32) -> Primitive {
        Primitive::TextBox {
            object_id: 1,
            shape_id: None,
            story_id: None,
            placeholder_type: None,
            placeholder_prompt: None,
            text_shadow: None,
            x: 0.0,
            y: 0.0,
            w: 10.0,
            h: 30.0,
            anchor: TextAnchor::Top,
            paragraphs: vec![paragraph(
                "abc",
                &[(0, 2, "https://a"), (2, 3, "https://b")],
            )],
            lines: vec![line("abc", 0, 20.0)],
            overflow,
            transform: SlideTransform {
                rotation_deg,
                ..Default::default()
            },
        }
    }

    #[test]
    fn links_clip_in_box_and_parent_coordinates() {
        let mut builder = PdfBuilder::new();
        let mut fonts = FontStore::new();
        fonts.register_slice(FONT).unwrap();
        let mut paint = paint(&mut builder, &fonts);
        let mut widths = |primitive| {
            paint.ops.clear();
            paint.memory = OpMemory::default();
            paint.primitive(&primitive, None).unwrap();
            paint
                .ops
                .iter()
                .filter_map(|op| match op {
                    Op::Link { rects, .. } => Some(rects[0].width / PT),
                    _ => None,
                })
                .collect::<Vec<_>>()
        };
        assert_eq!(widths(linked_box(false, 0.0)), [10.0]);
        assert_eq!(widths(linked_box(false, 45.0)), [10.0]);
        assert_eq!(widths(linked_box(true, 0.0)), [20.0, 10.0]);
        let clipped = widths(Primitive::Table {
            object_id: 2,
            shape_id: None,
            name: String::new(),
            label: String::new(),
            x: 0.0,
            y: 0.0,
            w: 30.0,
            h: 20.0,
            primitives: vec![linked_box(true, 90.0)],
            transform: SlideTransform::default(),
            grid: None,
        });
        assert_eq!(clipped.len(), 1);
        assert!((clipped[0] - 10.0).abs() < 0.001);
    }

    #[test]
    fn sparse_links_across_twenty_thousand_paragraphs() {
        let mut paragraphs = Vec::new();
        let mut lines = Vec::new();
        for i in 0..20_000 {
            paragraphs.push(if i % 20 == 19 {
                paragraph("x", &[(0, 1, "https://a")])
            } else {
                paragraph("x", &[])
            });
            lines.push(line("x", i * 2, i as f32 * 20.0));
        }
        assert_eq!(links(&paragraphs, &lines).len(), 1_000);
    }

    #[test]
    fn fonts_are_shared_by_program_across_stores() {
        let bold = include_bytes!("../../../packages/fonts/assets/LiberationSans-Bold.ttf");
        let mut builder = PdfBuilder::new();
        for (bytes, index) in [(FONT, 0), (FONT, 0), (bold.as_slice(), 1)] {
            let mut fonts = FontStore::new();
            let id = fonts.register_slice(bytes).unwrap();
            assert_eq!(id.to_u32(), 0);
            let font = paint(&mut builder, &fonts).pdf_font(id);
            assert_eq!(font, Some(PdfFontId(index)));
            assert_eq!(builder.document.fonts.len(), index as usize + 1);
        }
    }

    #[test]
    fn flipped_curves_have_filled_ends_or_an_undashed_arrow() {
        let fonts = FontStore::new();
        for (kind, count) in [
            ("triangle", 4),
            ("stealth", 5),
            ("diamond", 5),
            ("oval", 6),
            ("arrow", 3),
        ] {
            let end = serde_json::json!({"kind": kind, "width": 6, "length": 8});
            let shape = serde_json::from_value(serde_json::json!({
                "kind": "shape", "objectId": 1, "name": kind, "geometry": "curvedConnector2",
                "x": 0, "y": 0, "w": 80, "h": 40, "transform": {"flipH": true},
                "path": [{"type":"move","x":0,"y":0},
                         {"type":"quad","cpx":1,"cpy":0,"x":1,"y":1}],
                "stroke": {"width": 2, "color":"#000000", "dashed":true,
                           "headEnd":end,"tailEnd":end}
            }))
            .unwrap();
            let mut builder = PdfBuilder::new();
            let mut paint = paint(&mut builder, &fonts);
            paint.primitive(&shape, None).unwrap();
            assert!(paint.builder.warnings().is_empty());
            assert!(
                matches!(&paint.ops[2], Op::StrokePath { stroke, .. } if stroke.dash.is_some())
            );
            for op in &paint.ops[3..5] {
                let path = match op {
                    Op::StrokePath { path, stroke, .. } if kind == "arrow" => {
                        assert!(stroke.dash.is_none());
                        path
                    }
                    Op::FillPath { path, .. } if kind != "arrow" => path,
                    _ => panic!("unexpected {kind} end"),
                };
                assert_eq!(path.0.len(), count);
            }
        }
    }

    #[test]
    fn a_photo_is_turned_by_its_box_and_not_by_its_camera_tag() {
        let fonts = FontStore::new();
        for (orientation, w, h, rotation, upright) in [
            (6, 40.0, 20.0, 0.0, false),
            (6, 40.0, 20.0, 90.0, false),
            (6, 30.0, 25.0, 0.0, false),
            (3, 20.0, 40.0, 0.0, false),
            (6, 20.0, 40.0, 0.0, true),
            (6, 20.0, 40.0, 90.0, true),
        ] {
            let media = |_: &str| {
                let photo = include_bytes!("../../ooxml-raster/tests/fixtures/quarters.jpg");
                let mut photo = photo.to_vec();
                photo[30] = orientation;
                Some(photo)
            };
            let mut builder = PdfBuilder::new();
            let mut paint = paint(&mut builder, &fonts);
            paint.media = &media;
            let primitive = serde_json::from_value(serde_json::json!({
                "kind": "image", "objectId": 1, "name": "photo", "assetId": "photo",
                "x": 10, "y": 10, "w": w, "h": h, "transform": {"rotationDeg": rotation}
            }))
            .unwrap();
            paint.primitive(&primitive, None).unwrap();
            let ops = &paint.ops;
            let at = ops
                .iter()
                .position(|op| matches!(op, Op::Image { .. }))
                .unwrap();
            let Op::Image { rect, .. } = &ops[at] else {
                unreachable!()
            };
            let (w, h) = (w * PT, h * PT);
            if upright {
                let Op::Transform(PdfAffine([a, b, c, d, ..])) = ops[at - 1] else {
                    panic!("{ops:?}")
                };
                assert_eq!([a, b, c, d], [0.0, 1.0, -1.0, 0.0]);
                assert_eq!([rect.width, rect.height], [h, w]);
                assert_eq!(rect.x + h / 2.0, 10.0 * PT + w / 2.0);
                assert_eq!(rect.y + w / 2.0, 10.0 * PT + h / 2.0);
            } else {
                assert_eq!([rect.width, rect.height], [w, h]);
                assert_eq!([rect.x, rect.y], [10.0 * PT; 2]);
            }
        }
    }

    #[test]
    fn missing_images_and_placeholders_warn_once_for_nonempty_frames() {
        let mut builder = PdfBuilder::new();
        let fonts = FontStore::new();
        let mut paint = paint(&mut builder, &fonts);
        for w in [0, 10, 10] {
            for kind in ["image", "placeholder"] {
                let primitive = serde_json::from_value(serde_json::json!({
                    "kind": kind, "objectId": 1, "name": kind,
                    "x": 0, "y": 0, "w": w, "h": 10
                }))
                .unwrap();
                paint.primitive(&primitive, None).unwrap();
            }
            if w == 0 {
                assert!(paint.builder.warnings().is_empty());
            }
        }
        assert_eq!(
            builder.warnings(),
            [
                warning(Some(0), PdfWarningKind::ImageUndecodable),
                warning(Some(0), PdfWarningKind::OpUnsupported),
            ]
        );
    }

    fn text_ops(fonts: &FontStore, run: &PositionedTextRun) -> Vec<Op> {
        let mut builder = PdfBuilder::new();
        let mut paint = paint(&mut builder, fonts);
        paint.text_run(run, &line("", 0, 20.0)).unwrap();
        assert!(paint.builder.warnings().is_empty());
        paint.ops
    }

    #[test]
    fn rotated_text_keeps_tabs_and_letter_positions_across_fitted_pieces() {
        let mut fonts = FontStore::new();
        let face = fonts.register_slice(FONT).unwrap();
        let mut builder = PdfBuilder::new();
        for (index, text) in ["\tab", "a\tb", "ab\t", "a\tbc"].into_iter().enumerate() {
            let mut frame = linked_box(true, 30.0);
            let Primitive::TextBox {
                lines,
                paragraphs,
                w,
                ..
            } = &mut frame
            else {
                unreachable!()
            };
            *w = 60.0;
            paragraphs.clear();
            lines[0] = line(text, 7, 20.0);
            let run = &mut lines[0].runs[0];
            run.glyphs
                .retain(|g| text.as_bytes()[(g.cluster - 7) as usize] != b'\t');
            for glyph in &mut run.glyphs {
                let ch = char::from(text.as_bytes()[(glyph.cluster - 7) as usize]);
                glyph.glyph_id = u32::from(fonts.glyph_id(face, ch).unwrap().unwrap());
                glyph.advance = 8.0;
            }
            let list = SurfaceDisplayList {
                contract_version: crate::CONTRACT_VERSION,
                width: 200.0,
                height: 100.0,
                primitives: vec![frame],
                background: None,
                alt_text: Default::default(),
                title_shape: None,
            };
            builder
                .add_slide(PdfSlide {
                    list: &list,
                    fonts: &fonts,
                    media: &|_| None,
                    index: index as u32,
                    destination: &|_| None,
                })
                .unwrap();
            let page = &builder.document.pages[index];
            let mut read = String::new();
            let mut positions = Vec::new();
            for op in &page.ops {
                if let Op::GlyphRun(piece) = op {
                    if text.starts_with('\t') && read.is_empty() {
                        assert_eq!(piece.clusters[0].text, 1..2);
                    }
                    read.push_str(&piece.text);
                    positions.extend(piece.glyphs.iter().map(|g| piece.origin.x + g.x));
                }
            }
            assert_eq!(read, text);
            let expected: Vec<_> = text
                .bytes()
                .enumerate()
                .filter(|&(_, ch)| ch != b'\t')
                .map(|(i, _)| i as f32 * 10.0 * PT)
                .collect();
            assert_eq!(positions, expected);
        }
        let expected_memory: u64 = builder
            .document
            .pages
            .iter()
            .map(|page| size_of::<Page>() as u64 + buffer_memory(&page.ops) + ops_memory(&page.ops))
            .chain(builder.document.outline.iter().map(bookmark_memory))
            .sum();
        assert_eq!(builder.page_memory, expected_memory);
        let (doc, warnings) = builder.finish();
        assert!(warnings.is_empty());
        let output = ooxml_pdf::write(&doc, &Default::default()).unwrap();
        let pdf = String::from_utf8_lossy(&output.bytes);
        assert!(pdf.contains("<00610009>"));
        assert!(pdf.contains("<00620009>"));
    }

    #[test]
    fn fitted_letters_match_raster_positions_and_widths() {
        let mut fonts = FontStore::new();
        let mono = include_bytes!("../../../packages/fonts/assets/LiberationMono-Regular.ttf");
        let font = fonts.register_slice(mono).unwrap();
        let mut run = run("il1.a", 7);
        run.font_size_px = 8.0 * f32::from(fonts.metrics(font).unwrap().units_per_em)
            / fonts.advance_width(font, 'i').unwrap().unwrap();
        run.x = 40.0;
        run.baseline_offset_px = 3.0;
        run.underline = true;
        run.strike = Some("sngStrike".into());
        for glyph in &mut run.glyphs {
            glyph.x += run.x;
            glyph.advance = 8.0;
        }
        let ops = text_ops(&fonts, &run);
        let mut ops = ops.iter();
        let expected = [
            (40.0, 10.0),
            (50.0, 10.0),
            (61.0, 8.0),
            (71.0, 8.0),
            (80.0, 10.0),
        ];
        for (index, (x, width)) in expected.into_iter().enumerate() {
            let (scale, shift) = if width == 10.0 {
                assert_eq!(ops.next(), Some(&Op::PushState));
                let Some(Op::Transform(matrix)) = ops.next() else {
                    panic!("expected horizontal stretch")
                };
                let [scale, b, c, d, shift, f] = matrix.0;
                assert_eq!([b, c, d, f], [0.0, 0.0, 1.0, 0.0]);
                (scale, shift)
            } else {
                (1.0, 0.0)
            };
            let Some(Op::GlyphRun(piece)) = ops.next() else {
                panic!("expected letter")
            };
            assert_eq!(piece.reading_index, index as u32);
            assert_eq!(piece.text, run.text[index..index + 1]);
            assert_eq!(piece.glyphs.len(), 1);
            assert_eq!(piece.clusters[0].text, 0..1);
            let glyph = &piece.glyphs[0];
            let left = (piece.origin.x + glyph.x) * scale + shift;
            assert!((left - x * PT).abs() < 1e-4);
            assert!((piece.origin.y + glyph.y - 17.0 * PT).abs() < 1e-4);
            assert!((scale - width / 8.0).abs() < 1e-4);
            assert!((glyph.advance * scale - width * PT).abs() < 1e-4);
            if width == 10.0 {
                assert_eq!(ops.next(), Some(&Op::PopState));
            }
        }
        for offset in [0.08, -0.3] {
            let Some(Op::FillPath { path, .. }) = ops.next() else {
                panic!("expected one decoration across the run")
            };
            let y = 17.0 + offset * run.font_size_px;
            assert_eq!(*path, rect_path([40.0, y, 50.0, 1.0]));
        }
        assert!(ops.next().is_none());
    }

    #[test]
    fn unfitted_text_keeps_the_original_operation() {
        let mut fonts = FontStore::new();
        fonts.register_slice(FONT).unwrap();
        let mut run = run("ab", 7);
        run.glyphs[0].x_offset = 2.0;
        run.glyphs[1].y_offset = 19.0;
        let glyph = |id, x, y| Glyph {
            id,
            x,
            y,
            advance: 7.5,
        };
        let cluster = |start| Cluster {
            glyphs: start..start + 1,
            text: start..start + 1,
        };
        assert_eq!(
            text_ops(&fonts, &run),
            [Op::GlyphRun(GlyphRun {
                font: PdfFontId(0),
                size: 12.0,
                origin: Point { x: 1.5, y: 15.0 },
                glyphs: vec![glyph(1, 0.0, 0.0), glyph(2, 6.0, -0.75)],
                clusters: vec![cluster(0), cluster(1)],
                text: "ab".into(),
                level: 0,
                paint: PdfPaint::Solid(parse_color("#000000").unwrap()),
                mode: TextMode::Fill,
                reading_index: 0,
            })]
        );
    }

    #[test]
    fn bold_text_without_a_bold_face_strokes_its_fill() {
        let mut fonts = FontStore::new();
        fonts.register_slice(FONT).unwrap();
        let mut run = run("ab", 7);
        run.bold = true;
        let ops = text_ops(&fonts, &run);
        let [Op::GlyphRun(piece)] = ops.as_slice() else {
            panic!("expected the whole text on one run")
        };
        assert_eq!(piece.text, "ab");
        assert_eq!(
            piece.paint,
            PdfPaint::Solid(parse_color("#000000").unwrap())
        );
        let TextMode::FillStroke(stroke) = &piece.mode else {
            panic!("expected a filled and stroked run")
        };
        assert_eq!(stroke.join, LineJoin::Round);
        assert!(stroke.dash.is_none());
        let expected = piece.size * EMBOLDEN_EM_PER_SIDE * 2.0;
        assert!((stroke.width - expected).abs() < 1e-6, "{stroke:?}");

        let mut faded = run.clone();
        faded.color = "#00000080".into();
        let ops = text_ops(&fonts, &faded);
        let [
            Op::Group {
                opacity,
                ops: inner,
            },
        ] = ops.as_slice()
        else {
            panic!("expected the translucent run in one group")
        };
        assert!((*opacity - 128.0 / 255.0).abs() < 1e-6, "{opacity}");
        let [Op::GlyphRun(piece)] = inner.as_slice() else {
            panic!("expected the whole text on one run in the group")
        };
        assert_eq!(piece.text, "ab");
        assert_eq!(
            piece.paint,
            PdfPaint::Solid(parse_color("#000000").unwrap())
        );
        assert!(matches!(piece.mode, TextMode::FillStroke(_)));

        faded.glyphs[1].x += 5.0;
        faded.width = 25.0;
        let ops = text_ops(&fonts, &faded);
        let [Op::Group { ops: inner, .. }] = ops.as_slice() else {
            panic!("expected all pieces in one group")
        };
        let pieces = inner.iter().filter(|op| matches!(op, Op::GlyphRun(_)));
        assert_eq!(pieces.count(), 2);

        let bold_bytes = include_bytes!("../../../packages/fonts/assets/LiberationSans-Bold.ttf");
        let mut bold_fonts = FontStore::new();
        bold_fonts.register_slice(bold_bytes).unwrap();
        let ops = text_ops(&bold_fonts, &run);
        let [Op::GlyphRun(piece)] = ops.as_slice() else {
            panic!("expected the whole text on one run")
        };
        assert_eq!(piece.text, "ab");
        assert_eq!(piece.mode, TextMode::Fill);
    }

    #[test]
    fn fitted_ligature_uses_piece_local_utf8_and_the_substitute_pitch() {
        let mut fonts = FontStore::new();
        let face = include_bytes!("../../../packages/fonts/assets/Carlito-Regular.ttf");
        let base = fonts.register_slice(face).unwrap();
        let metrics = ooxml_text::RequestedLineMetrics {
            units_per_em: 2048,
            hhea_ascender: 1900,
            hhea_descender: -600,
            hhea_line_gap: 0,
            east_asian: false,
            advance_scale: 1.25,
        };
        let font = fonts.register_substitute(base, metrics).unwrap();
        let mut run = run("😀éfi", 7);
        run.font_id = font.to_u32();
        run.glyphs.retain(|g| g.glyph_id < 100);
        run.glyphs[0].advance = 8.0;
        let shaped = ooxml_text::shape(&fonts, font, "éfi", run.font_size_px, &[]).unwrap();
        run.width = 10.0 + 1.25 * shaped.iter().map(|g| g.x_advance).sum::<f32>();
        let ops = text_ops(&fonts, &run);
        let pieces: Vec<_> = ops
            .iter()
            .filter_map(|op| match op {
                Op::GlyphRun(piece) => Some(piece),
                _ => None,
            })
            .collect();
        assert_eq!(pieces.len(), 2);
        assert_eq!(pieces[0].text, "😀");
        assert_eq!(pieces[0].clusters[0].text, 0..4);
        let second = pieces[1];
        assert_eq!(second.text, "éfi");
        assert_eq!(second.clusters.len(), 2);
        assert_eq!(second.clusters[0].text, 0..2);
        assert_eq!(second.clusters[1].text, 2..4);
        assert_eq!(second.clusters[1].glyphs, 1..2);
        let Op::Transform(matrix) = &ops[ops.len() - 3] else {
            panic!("expected a stretched second piece")
        };
        assert!((matrix.0[0] - 1.25 * 1.25).abs() < 1e-4);
        let advance = shaped[0].x_advance * PT / 1.25;
        assert!((second.glyphs[0].advance - advance).abs() < 1e-4);
        assert!((second.glyphs[1].x - advance).abs() < 1e-4);
    }

    #[test]
    fn rtl_text_keeps_logical_text_and_visual_glyph_order() {
        let mut fonts = FontStore::new();
        fonts.register_slice(FONT).unwrap();
        let mut run = run("אבג", 7);
        run.glyphs.retain(|g| g.glyph_id < 100);
        run.glyphs.reverse();
        for (glyph, x) in run.glyphs.iter_mut().zip([0.0, 9.0, 18.0]) {
            glyph.x = x;
        }
        let ops = text_ops(&fonts, &run);
        let [Op::GlyphRun(rtl)] = ops.as_slice() else {
            panic!("expected a single RTL run")
        };
        assert_eq!(rtl.level, 1);
        assert_eq!(rtl.text, run.text);
        for (index, range) in [4..6, 2..4, 0..2].into_iter().enumerate() {
            assert_eq!(rtl.clusters[index].text, range);
            assert_eq!(rtl.glyphs[index].id, 3 - index as u16);
            assert_eq!(rtl.glyphs[index].x, index as f32 * 9.0 * PT);
        }
    }

    #[test]
    fn long_fitted_run_emits_each_letter_once() {
        let mut fonts = FontStore::new();
        fonts.register_slice(FONT).unwrap();
        let mut run = run(&"a".repeat(50_000), 7);
        for glyph in &mut run.glyphs {
            glyph.advance = 8.0;
        }
        let ops = text_ops(&fonts, &run);
        let mut count = 0;
        for op in ops {
            if let Op::GlyphRun(piece) = op {
                assert_eq!(piece.reading_index, count);
                assert_eq!(piece.text, "a");
                assert_eq!(piece.clusters[0].text, 0..1);
                count += 1;
            }
        }
        assert_eq!(count, 50_000);
    }

    #[test]
    fn a_repeated_cluster_maps_its_text_only_once() {
        let clusters = glyph_clusters([2, 2, 0, 2].into_iter(), 4);
        assert_eq!(clusters.len(), 3);
        assert_eq!(clusters[0].glyphs, 0..2);
        assert_eq!(clusters[0].text, 2..4);
        assert_eq!(clusters[1].text, 0..2);
        assert_eq!(clusters[2].text, 2..2);
    }

    #[test]
    fn clusters_cover_the_glyphs_in_order() {
        let run = run("aé€ b", 7);
        let clusters = clusters_for(&run);
        let mut glyph = 0u32;
        let mut previous_text_end = 0usize;
        for cluster in &clusters {
            assert_eq!(cluster.glyphs.start, glyph);
            assert!(cluster.glyphs.end > cluster.glyphs.start);
            glyph = cluster.glyphs.end;
            let start = cluster.text.start as usize;
            let end = cluster.text.end as usize;
            assert!(start >= previous_text_end, "{clusters:?}");
            assert!(run.text.get(start..end).is_some(), "{clusters:?}");
            previous_text_end = end;
        }
        assert_eq!(glyph as usize, run.glyphs.len());
    }

    #[test]
    fn long_runs_stay_linear() {
        let text: String = std::iter::repeat_n('m', 50_000).collect();
        let run = run(&text, 0);
        let clusters = clusters_for(&run);
        assert_eq!(clusters.len(), 50_000);
        assert_eq!(clusters[49_999].text, 49_999..50_000);
    }

    #[test]
    fn malformed_colors_are_rejected_instead_of_panicking() {
        assert_eq!(parse_color("€€"), None);
        assert_eq!(parse_color("#€€"), None);
        assert_eq!(parse_color("#12345z"), None);
        assert_eq!(parse_color(""), None);
        let color = parse_color("#FF8800CC").unwrap();
        assert_eq!((color.r, color.g, color.b, color.a), (255, 136, 0, 204));
        assert_eq!(parse_color("transparent").map(|color| color.a), Some(0));
    }
}
